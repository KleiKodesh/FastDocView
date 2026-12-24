using System.Collections.Concurrent;
using System.Diagnostics;
using System.Text;

namespace FastDocView.Html;

/// <summary>
/// Installed TrueType / OpenType font files (OpenType 1.9 "Font file": the table directory, a 'ttcf' collection header, the
/// name table), read only - nothing is written. Windows says whether a family is installed and which file has its face
/// (<see cref="WindowsFontFamilies"/>); only that file is opened, by whoever reads it. Office's cloud fonts
/// (%LocalAppData%/Microsoft/FontCache/4/CloudFonts, one folder per family, downloaded on demand) are not installed in Windows, but Word
/// draws with them: a family Windows does not have is looked for in the folder of its name (<see cref="FontSearchName"/>).
/// LibreOffice does not look there (vcl/win/gdi/salfont.cxx WinSalGraphics::GetDevFontList: the system's fonts and its own). Not on Windows every look-up is null.
/// A missing style: of an installed family Windows chooses the face, of a cloud font the nearest one is taken (bold italic: bold, italic, regular).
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

    /// <summary>For the tests: another folder of cloud fonts.</summary>
    internal static void UseCloudFontsForTest(string? folder) => CloudFonts = new Lazy<string?>(() => folder);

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

    /// <summary>A font file opened to look for a font in it. The file a look-up gave: <see cref="OpenFound"/>.</summary>
    public static FileStream Open(string path)
    {
        WordDrawTimes.AddSearchedFile();
        return OpenFound(path);
    }

    /// <summary>The file a look-up gave, opened to read the font's measures.</summary>
    public static FileStream OpenFound(string path)
    {
        Interlocked.Increment(ref _openedFiles);
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
    }

    /// <summary>For the tests: how many font files this process has opened.</summary>
    internal static long OpenedFiles => Interlocked.Read(ref _openedFiles);
    private static long _openedFiles;

    /// <summary>The file and face of an installed family's regular face; null when no font file has that name.</summary>
    public static (string Path, int Face)? Find(string family) => Find(family, false, false);

    /// <summary>The file and face of a family in a style (a style it has not: see the class); null when no font file has that name.</summary>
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
        string wanted = FontSearchName.Of(family);
        if (wanted.Length == 0) return null;
        string? folder = null;      // of the longest name the family's begins with: "Yu Gothic Light" may be in "Yu Gothic" (the names in the files decide)
        int length = 0;
        try
        {
            foreach (string one in Directory.EnumerateDirectories(cloud))
            {
                string name = FontSearchName.Of(Path.GetFileName(one));
                if (name.Length > length && wanted.StartsWith(name, StringComparison.Ordinal)) (folder, length) = (one, name.Length);
            }
            if (folder is null) return null;
            // a typographic family name (ID 16) counts only when no face has the name as its family / full name (IDs 1 / 4): Windows resolves a family by ID 1,
            // and Yu Gothic Light's ID 16 is Yu Gothic too, in the same style, so that the first file listed took the regular slot (SmartArt sizes 2500 for 2800)
            var faces = new (string Path, int Face)?[4];
            var typographic = new (string Path, int Face)?[4];
            foreach (string path in Directory.EnumerateFiles(folder))
                if (IsFontFile(path)) AddFaces(path, faces, typographic, wanted);
            return Pick(faces, style) ?? Pick(typographic, style);
        }
        catch (Exception exception) when (IsUnreadable(exception)) { return null; }
    }

    private static bool IsFontFile(string path) => Path.GetExtension(path).ToLowerInvariant() is ".ttf" or ".otf" or ".ttc";

    /// <summary>The wanted style, else the nearest one (bold italic: bold, italic, regular); null when the family has no face.</summary>
    private static (string Path, int Face)? Pick((string Path, int Face)?[] faces, int style)
    {
        int[] order = style switch { 3 => [3, 1, 2, 0], 2 => [2, 0, 3, 1], 1 => [1, 0, 3, 2], _ => [0, 1, 2, 3] };
        foreach (int s in order) if (faces[s] is { } face) return face;
        return null;
    }

    /// <summary>Records each face of a file under its style, when its family or full name is <paramref name="wanted"/> (a <see cref="FontSearchName"/>), or its typographic family's.</summary>
    private static void AddFaces(string path, (string Path, int Face)?[] faces, (string Path, int Face)?[] typographic, string wanted)
    {
        try
        {
            using FileStream stream = Open(path);
            List<long> offsets = FaceOffsets(stream);
            for (int face = 0; face < offsets.Count; face++)
            {
                var tables = Tables(stream, offsets[face]);
                if (!tables.TryGetValue("name", out var name)) continue;
                byte[] names = Read(stream, name);
                var named = Names(names, 1, 4).Any(one => FontSearchName.Of(one) == wanted) ? faces : Names(names, 16).Any(one => FontSearchName.Of(one) == wanted) ? typographic : null;
                if (named is not null) named[StyleOf(stream, tables)] ??= (path, face);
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
    public static List<string> Names(byte[] name) => Names(name, 1, 4, 16);

    /// <summary>The names of these kinds (name IDs).</summary>
    public static List<string> Names(byte[] name, params int[] ids)
    {
        var names = new List<string>();
        int count = U16(name, 2), strings = U16(name, 4);
        for (int i = 0; i < Math.Min(count, 1024) && 6 + i * 12 + 12 <= name.Length; i++)
        {
            int at = 6 + i * 12;
            int platform = U16(name, at), encoding = U16(name, at + 2), id = U16(name, at + 6), length = U16(name, at + 8), offset = U16(name, at + 10);
            if (Array.IndexOf(ids, id) < 0 || platform != 3 || encoding is not (0 or 1) || strings + offset + length > name.Length) continue;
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
