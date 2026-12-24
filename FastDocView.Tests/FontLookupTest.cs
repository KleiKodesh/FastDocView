using System.Diagnostics;
using FastDocView.Docx;
using FastDocView.Html;

namespace FastDocView.Tests;

/// <summary>
/// What finding a font's file costs, in a process of its own (the first look-up is the dear one), and whether every installed name leads to the
/// right file. Only on Windows: elsewhere no font file is looked for.
/// </summary>
internal static class FontLookupTest
{
    private const string NotInstalled = "No Such Family 7";
    private static readonly string[] StyleNames = ["regular", "bold", "italic", "bold italic"];

    public static void Run()
    {
        TestReport.Step("Font look-ups: a document's first draw, a family that is not installed, every installed name");
        if (Environment.OSVersion.Platform != PlatformID.Win32NT)
        {
            TestReport.Check(WordFontFile.Find(NotInstalled) is null, "not on Windows: no font file, no error");
            CloudFonts();
            return;
        }
        FirstDraw();
        double missing = Milliseconds(() => WordFontFile.Find("Another Such Family 8"));
        double again = Milliseconds(() => WordFontFile.Find(NotInstalled));
        double installed = Milliseconds(() => WordFontFile.Find("Arial"));
        // an equation's font by step: Windows asked for its file, the file opened, the table directory and three numbers read
        double equationFile = Milliseconds(() => WordFontFile.Find("Cambria Math"));
        double equationOpen = WordFontFile.Find("Cambria Math") is { } math ? Milliseconds(() => WordFontFile.Open(math.Path).Dispose()) : 0;
        double equation = Milliseconds(() => WordMathFontReader.LineHeight("Cambria Math"));
        double equationAgain = WordFontFile.Find("Cambria Math") is not null ? Milliseconds(() => WordMathFontReader.Variants("Cambria Math")) : 0;
        double arialMetrics = Milliseconds(() => WordFontMetrics.Of("Arial"));
        Console.WriteLine($"   TIME  look-ups after it: another family not installed {missing:0.0} ms, the first one again {again:0.000} ms, Arial {installed:0.0} ms, its metrics {arialMetrics:0.0} ms; an equation's font: its file {equationFile:0.0} ms, opened {equationOpen:0.0} ms, its line height read {equation:0.0} ms, its stretched signs {equationAgain:0.0} ms");
        EveryName();
        CloudFonts();
    }

    /// <summary>
    /// Office's cloud fonts, in folders made for it: by the folder's name and by the name in another language, the same at the first look-up and later, no
    /// font file opened but the family's own. No family Windows has here is used (they would be found there).
    /// </summary>
    private static void CloudFonts()
    {
        TestReport.Step("Office's cloud fonts: a family by its English name and by its name in another language");
        string cloud = Path.Combine(TestReport.OutputDirectory, "cloud-fonts");
        if (Directory.Exists(cloud)) Directory.Delete(cloud, recursive: true);
        string regular = Write("HGMinchoE", "1.ttf", 0, "HGMinchoE", "HG明朝E"), bold = Write("HGMinchoE", "2.ttf", 1, "HGMinchoE", "HG明朝E");
        string soei = Write("HGSoeiKakugothicUB", "3.ttf", 0, "HGSoeiKakugothicUB", "HG創英角ｺﾞｼｯｸUB");
        string semi = Write("HGPGothicE", "4.ttf", 0, "HGPGothicE Semi", "HGPｺﾞｼｯｸE Semi");
        Write("Of A Name Without A Table", "5.ttf", 0, "Of A Name Without A Table", "雲明朝");
        File.WriteAllText(Path.Combine(cloud, "HGMinchoE", "broken.ttf"), "no font");
        try
        {
            WordFontFile.UseCloudFontsForTest(cloud);
            long opened = WordFontFile.OpenedFiles;
            TestReport.Check(WordFontFile.Find("HG明朝E") == (regular, 0), "by its name in Japanese, first thing");
            TestReport.Check(WordFontFile.OpenedFiles - opened == 3, $"only the files of its folder opened ({WordFontFile.OpenedFiles - opened})");
            TestReport.Check(WordFontFile.Find("ＨＧ明朝Ｅ") == (regular, 0) && WordFontFile.Find("hgminchoe", true, false) == (bold, 0) && WordFontFile.Find("HG明朝E", true, true) == (bold, 0),
                             "in full-width letters, in English, each style its file, bold italic by the nearest");
            TestReport.Check(WordFontFile.Find("HG創英角ｺﾞｼｯｸUB") == (soei, 0), "a second family");
            TestReport.Check(WordFontFile.Find("HGPｺﾞｼｯｸE Semi") == (semi, 0) && WordFontFile.Find("HGPGothicE Semi") == (semi, 0) && WordFontFile.Find("HGPGothicE Demi") is null,
                             "a weight of a family, in the family's folder; one that is not there: none");
            opened = WordFontFile.OpenedFiles;
            TestReport.Check(WordFontFile.Find("雲明朝") is null && WordFontFile.Find("雲明朝 ") is null && WordFontFile.OpenedFiles == opened, "a name not in the table: none, whenever asked, and no file searched for it");
            TestReport.Check(WordFontFile.Find("--") is null, "a name of signs alone: none");
            WordFontFile.UseCloudFontsForTest(null);
            TestReport.Check(WordFontFile.Find("HGSMinchoE") is null, "no such folder: none, no error");
        }
        finally { WordFontFile.UseCloudFontsForTest(null); }
        (string Name, string Searched)[] names = [("游明朝", "yumincho"), ("游ゴシック Light", "yugothiclight"), ("Yu Gothic Light", "yugothiclight"), ("맑은 고딕", "malgungothic"), ("等线 Light", "dengxianlight"),
                            ("ＭＳ 明朝", "msmincho"), ("HG丸ｺﾞｼｯｸM-PRO", "hgmarugothicmpro"), ("新細明體-ExtB", "pmingliuextb"), ("David", "david"), ("דוד", "דוד"), ("雲明朝 Light", "雲明朝light")];
        foreach (var one in names) TestReport.Check(FontSearchName.Of(one.Name) == one.Searched, $"the search name of {one.Name}: {FontSearchName.Of(one.Name)}");

        string Write(string folder, string file, int style, params string[] names)
        {
            Directory.CreateDirectory(Path.Combine(cloud, folder));
            string path = Path.Combine(cloud, folder, file);
            File.WriteAllBytes(path, FontOf(style, names));
            return path;
        }
    }

    /// <summary>A font file of a head and a name table alone (OpenType 1.9 "Font file"): its family name in English, then in Japanese.</summary>
    private static byte[] FontOf(int style, string[] names)
    {
        var name = new List<byte>();
        void Word(List<byte> to, int value) { to.Add((byte)(value >> 8)); to.Add((byte)value); }
        void Long(List<byte> to, int value) { Word(to, value >> 16); Word(to, value & 0xFFFF); }
        Word(name, 0); Word(name, names.Length); Word(name, 6 + 12 * names.Length);
        int offset = 0;
        for (int i = 0; i < names.Length; i++)
        {
            int length = names[i].Length * 2;
            foreach (int value in new[] { 3, 1, i == 0 ? 0x409 : 0x411, 1, length, offset }) Word(name, value);
            offset += length;
        }
        foreach (string one in names) name.AddRange(System.Text.Encoding.BigEndianUnicode.GetBytes(one));
        var head = new byte[54];
        head[45] = (byte)style;      // macStyle
        var font = new List<byte>();
        Long(font, 0x00010000); Word(font, 2); Word(font, 0); Word(font, 0); Word(font, 0);
        font.AddRange("head"u8.ToArray()); Long(font, 0); Long(font, 44); Long(font, head.Length);
        font.AddRange("name"u8.ToArray()); Long(font, 0); Long(font, 44 + head.Length); Long(font, name.Count);
        font.AddRange(head);
        font.AddRange(name);
        return font.ToArray();
    }

    /// <summary>The first look-up of a process, alone (nothing of ours compiled or drawn beside it but the look-up): what Windows itself takes.</summary>
    public static void RunFirst()
    {
        TestReport.Step("The first font look-up of a process, alone");
        double first = Milliseconds(() => WordFontFile.Find(NotInstalled)), next = Milliseconds(() => WordFontFile.Find("Another Such Family 8"));
        Console.WriteLine($"   TIME  the first look-up of a process {first:0.0} ms, the next {next:0.00} ms");
        TestReport.Check(WordFontFile.OpenedFiles == 0, $"no font file opened ({WordFontFile.OpenedFiles})");
    }

    /// <summary>Two paragraphs in a font that is not installed, drawn first thing in the process, while an edit's read asks for the document.</summary>
    private static void FirstDraw()
    {
        string path = DocxFormatEditTest.WritePackage("font-lookup-v1.docx", "",
            string.Concat(Enumerable.Range(0, 2).Select(i => $"<w:p><w:r><w:rPr><w:rFonts w:ascii=\"{NotInstalled}\" w:hAnsi=\"{NotInstalled}\" w:cs=\"{NotInstalled}\"/></w:rPr><w:t>paragraph {i}</w:t></w:r></w:p>")));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.RunTexts(0);        // this path's own first run is not the font's
        long opened = WordFontFile.OpenedFiles;
        double drawn = 0, waited = 0;
        using (var begun = new ManualResetEventSlim())
        {
            Task drawing = Task.Run(() => { begun.Set(); drawn = Milliseconds(() => document.RenderBlocks(0, 2)); });
            begun.Wait();
            Thread.Sleep(5);
            waited = Milliseconds(() => document.RunTexts(1));
            drawing.Wait();
        }
        opened = WordFontFile.OpenedFiles - opened;
        double second = Milliseconds(() => document.RenderBlocks(0, 2));
        Console.WriteLine($"   TIME  first draw of 2 paragraphs in a font that is not installed: {drawn:0.0} ms, {opened} font files opened; another read of the document meanwhile waited {waited:0.0} ms; the second draw {second:0.00} ms");
        TestReport.Check(opened == 0, $"a family that is not installed opens no font file ({opened} opened)");
    }

    /// <summary>Every name of every font file, as the files' own name tables say it: the look-up gives a face of that name, in the style asked for when there is one.</summary>
    private static void EveryName()
    {
        var clock = Stopwatch.StartNew();
        Dictionary<string, (string Path, int Face)?[]> names = Scan(out int files);
        double scan = clock.Elapsed.TotalMilliseconds;
        clock.Restart();
        Scan(out _);
        Console.WriteLine($"   TIME  reading the names of all {files} font files: {scan:0} ms, again {clock.Elapsed.TotalMilliseconds:0} ms");
        int asked = 0;
        var wrong = new List<string>();
        clock.Restart();
        foreach (var name in names)
            for (int style = 0; style < 4; style++)
            {
                asked++;
                (string Path, int Face)? found = WordFontFile.Find(name.Key, (style & 1) != 0, (style & 2) != 0), wanted = Nearest(name.Value, style);
                if (!Same(found, wanted)) wrong.Add($"{(found is null ? "none" : name.Value[style] is null ? "no such style" : "other face")} | {name.Key} | {(StyleNames[style])}: {Text(found)}, by the files {Text(wanted)}");
            }
        Console.WriteLine($"   TIME  {asked} look-ups of installed names: {clock.Elapsed.TotalMilliseconds:0} ms");
        wrong.Sort(StringComparer.Ordinal);      // by cause
        foreach (string one in wrong.Take(200)) Console.WriteLine("[font] " + one);      // "[": the lines Harness modes lets through
        TestReport.Check(wrong.Count == 0, $"every installed name leads to the file its name table is in ({wrong.Count} of {asked} do not)");
    }

    private static bool Same((string Path, int Face)? a, (string Path, int Face)? b)
        => a is null ? b is null : b is not null && a.Value.Face == b.Value.Face && string.Equals(a.Value.Path, b.Value.Path, StringComparison.OrdinalIgnoreCase);

    private static string Text((string Path, int Face)? one) => one is { } face ? Path.GetFileName(face.Path) + "#" + face.Face : "none";

    private static (string Path, int Face)? Nearest((string Path, int Face)?[] faces, int style)
    {
        int[] order = style switch { 3 => [3, 1, 2, 0], 2 => [2, 0, 3, 1], 1 => [1, 0, 3, 2], _ => [0, 1, 2, 3] };
        foreach (int one in order) if (faces[one] is { } face) return face;
        return null;
    }

    /// <summary>Family and full names (IDs 1 / 4) to the file and face of each style, from every font file.</summary>
    private static Dictionary<string, (string Path, int Face)?[]> Scan(out int files)
    {
        var names = new Dictionary<string, (string Path, int Face)?[]>(StringComparer.OrdinalIgnoreCase);
        files = 0;
        foreach (string folder in WordFontFile.Folders())
        {
            if (!Directory.Exists(folder)) continue;
            foreach (string path in Directory.EnumerateFiles(folder))
            {
                if (Path.GetExtension(path).ToLowerInvariant() is not (".ttf" or ".otf" or ".ttc")) continue;
                files++;
                try
                {
                    using FileStream stream = WordFontFile.Open(path);
                    List<long> faces = WordFontFile.FaceOffsets(stream);
                    for (int face = 0; face < faces.Count; face++)
                    {
                        var tables = WordFontFile.Tables(stream, faces[face]);
                        if (!tables.TryGetValue("name", out var name)) continue;
                        int style = tables.TryGetValue("head", out var head) ? WordFontFile.U16(WordFontFile.Read(stream, head), 44) & 3 : 0;
                        foreach (string one in WordFontFile.Names(WordFontFile.Read(stream, name), typographicFamily: false))
                        {
                            if (!names.TryGetValue(one, out var styles)) names[one] = styles = new (string, int)?[4];
                            styles[style] ??= (path, face);
                        }
                    }
                }
                catch (Exception exception) when (WordFontFile.IsUnreadable(exception)) { }
            }
        }
        return names;
    }

    private static double Milliseconds(Action action)
    {
        var clock = Stopwatch.StartNew();
        action();
        return clock.Elapsed.TotalMilliseconds;
    }
}
