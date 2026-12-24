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
        // as Yu Gothic: the light weight, regular by its style too, is of the same typographic family (ID 16); two families, so that in one the light file is listed first
        string light = Path.Combine(cloud, "HGSGothicE", "1.ttf"), plain = Write("HGSGothicE", "2.ttf", 0, "HGSGothicE", "HGSｺﾞｼｯｸE");
        File.WriteAllBytes(light, FontOf(0, ["HGSGothicE Light"], "HGSGothicE"));
        string otherPlain = Write("HGSMinchoE", "1.ttf", 0, "HGSMinchoE");
        File.WriteAllBytes(Path.Combine(cloud, "HGSMinchoE", "2.ttf"), FontOf(0, ["HGSMinchoE Light"], "HGSMinchoE"));
        Directory.CreateDirectory(Path.Combine(cloud, "HGPMinchoE"));
        string grouped = Path.Combine(cloud, "HGPMinchoE", "1.ttf");
        File.WriteAllBytes(grouped, FontOf(0, ["HGPMinchoE Light"], "HGPMinchoE"));
        try
        {
            WordFontFile.UseCloudFontsForTest(cloud);
            long opened = WordFontFile.OpenedFiles;
            TestReport.Check(WordFontFile.Find("HG明朝E") == (regular, 0), "by its name in Japanese, first thing");
            TestReport.Check(WordFontFile.OpenedFiles - opened == 3, $"only the files of its folder opened ({WordFontFile.OpenedFiles - opened})");
            TestReport.Check(WordFontFile.Find("ＨＧ明朝Ｅ") == (regular, 0) && WordFontFile.Find("hgminchoe", true, false) == (bold, 0) && WordFontFile.Find("HG明朝E", true, true) == (bold, 0),
                             "in full-width letters, in English, each style its file, bold italic by the nearest");
            TestReport.Check(WordFontFile.Find("HG創英角ｺﾞｼｯｸUB") == (soei, 0), "a second family");
            TestReport.Check(WordFontFile.Find("HGSｺﾞｼｯｸE") == (plain, 0) && WordFontFile.Find("HGSGothicE Light") == (light, 0) && WordFontFile.Find("HGSMinchoE") == (otherPlain, 0),
                             "the regular face, not a light one of the same typographic family, whichever file is listed first");
            TestReport.Check(WordFontFile.Find("HGPMinchoE") == (grouped, 0), "a typographic family's name that no face has for itself");
            TestReport.Check(WordFontFile.Find("HGPｺﾞｼｯｸE Semi") == (semi, 0) && WordFontFile.Find("HGPGothicE Semi") == (semi, 0) && WordFontFile.Find("HGPGothicE Demi") is null,
                             "a weight of a family, in the family's folder; one that is not there: none");
            opened = WordFontFile.OpenedFiles;
            TestReport.Check(WordFontFile.Find("雲明朝") is null && WordFontFile.Find("雲明朝 ") is null && WordFontFile.OpenedFiles == opened, "a name not in the table: none, whenever asked, and no file searched for it");
            TestReport.Check(WordFontFile.Find("--") is null, "a name of signs alone: none");
            WordFontFile.UseCloudFontsForTest(null);
            TestReport.Check(WordFontFile.Find("HGPSoeiKakugothicUB") is null, "no such folder: none, no error");
        }
        finally { WordFontFile.UseCloudFontsForTest(null); }
        (string Name, string Searched)[] names = [("游明朝", "yumincho"), ("游ゴシック Light", "yugothiclight"), ("Yu Gothic Light", "yugothiclight"), ("맑은 고딕", "malgungothic"), ("等线 Light", "dengxianlight"),
                            ("ＭＳ 明朝", "msmincho"), ("HG丸ｺﾞｼｯｸM-PRO", "hgmarugothicmpro"), ("新細明體-ExtB", "pmingliuextb"), ("David", "david"), ("דוד", "דוד"), ("雲明朝 Light", "雲明朝light"), ("HGPｺﾞｼｯｸE Semi", "hgpgothicesemi"), ("MSP明朝 Bold", "mspminchobold")];
        foreach (var one in names) TestReport.Check(FontSearchName.Of(one.Name) == one.Searched, $"the search name of {one.Name}: {FontSearchName.Of(one.Name)}");

        string Write(string folder, string file, int style, params string[] names)
        {
            Directory.CreateDirectory(Path.Combine(cloud, folder));
            string path = Path.Combine(cloud, folder, file);
            File.WriteAllBytes(path, FontOf(style, names));
            return path;
        }
    }

    /// <summary>A font file of a head and a name table alone (OpenType 1.9 "Font file"): its family name in English, then in Japanese; its typographic family (ID 16), when given.</summary>
    private static byte[] FontOf(int style, string[] families, string? typographicFamily = null)
    {
        string[] names = typographicFamily is null ? families : [.. families, typographicFamily];
        var name = new List<byte>();
        void Word(List<byte> to, int value) { to.Add((byte)(value >> 8)); to.Add((byte)value); }
        void Long(List<byte> to, int value) { Word(to, value >> 16); Word(to, value & 0xFFFF); }
        Word(name, 0); Word(name, names.Length); Word(name, 6 + 12 * names.Length);
        int offset = 0;
        for (int i = 0; i < names.Length; i++)
        {
            int length = names[i].Length * 2;
            foreach (int value in new[] { 3, 1, i == 0 || i == families.Length ? 0x409 : 0x411, i < families.Length ? 1 : 16, length, offset }) Word(name, value);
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
        int opened = 0;      // by the draw's own thread: Begin reads an equation's font beside it
        double drawn = 0, waited = 0;
        using (var begun = new ManualResetEventSlim())
        {
            Task drawing = Task.Run(() => { begun.Set(); int before = WordDrawTimes.Take().FontFiles; drawn = Milliseconds(() => document.RenderBlocks(0, 2)); opened = WordDrawTimes.Take().FontFiles - before; });
            begun.Wait();
            Thread.Sleep(5);
            waited = Milliseconds(() => document.RunTexts(1));
            drawing.Wait();
        }
        double second = Milliseconds(() => document.RenderBlocks(0, 2));
        Console.WriteLine($"   TIME  first draw of 2 paragraphs in a font that is not installed: {drawn:0.0} ms, {opened} font files opened to find it; another read of the document meanwhile waited {waited:0.0} ms; the second draw {second:0.00} ms");
        TestReport.Check(opened == 0, $"a family that is not installed opens no font file ({opened} opened)");
    }

    /// <summary>
    /// Every family name of every font file, as the files' own name tables say it (IDs 1 and 16): the look-up gives a face of that name, and the style asked
    /// for when the family has it. A style it has not is Windows' own choice among the family's faces. Full names (ID 4) are in no font list, but GDI
    /// finds a face by them: those it cannot are told by their cause.
    /// </summary>
    private static void EveryName()
    {
        var clock = Stopwatch.StartNew();
        List<Face> faces = Scan(out int files);
        double scan = clock.Elapsed.TotalMilliseconds;
        clock.Restart();
        Scan(out _);
        Console.WriteLine($"   TIME  reading the names of all {files} font files: {scan:0} ms, again {clock.Elapsed.TotalMilliseconds:0} ms");
        int asked = 0, chosen = 0;
        var wrong = new List<string>();
        clock.Restart();
        foreach (var family in faces.SelectMany(face => face.Families.Concat(face.TypographicFamilies).Select(name => (Name: name, Face: face))).GroupBy(one => one.Name, one => one.Face, StringComparer.OrdinalIgnoreCase))
            for (int style = 0; style < 4; style++)
            {
                asked++;
                (string Path, int Index)? found = WordFontFile.Find(family.Key, (style & 1) != 0, (style & 2) != 0);
                Face? given = found is { } one ? family.FirstOrDefault(face => face.Index == one.Index && string.Equals(face.Path, one.Path, StringComparison.OrdinalIgnoreCase)) : null;
                if (given is null && found is { } other && FacesOf(other.Path).FirstOrDefault(face => face.Index == other.Index) is { } itself)
                {
                    // not in the font folders (an app's own font, registered where it is), or a variable font's file, which names its default instance ("X Italic")
                    List<string> names = [.. itself.Families, .. itself.TypographicFamilies];
                    Console.WriteLine($"[font] by the file's own names: {family.Key} | {StyleNames[style]}: {other.Path}, variable {itself.IsVariable}: {string.Join("; ", names.Distinct())}");
                    if (names.Any(name => string.Equals(name, family.Key, StringComparison.OrdinalIgnoreCase) || (itself.IsVariable && name.StartsWith(family.Key + " ", StringComparison.OrdinalIgnoreCase)))) given = itself;
                }
                // ID 1 names four styles at most, one face each; ID 16 any number of faces. A name that is some face's ID 1 has the styles of those
                // faces alone, as GDI groups them: Yu Mincho Demibold is bold by its style, and only its ID 16 is Yu Mincho (scripts/word-font-name-probe.ps1)
                bool isNamedById1 = family.Any(face => face.Families.Contains(family.Key, StringComparer.OrdinalIgnoreCase));
                bool hasStyle = family.Any(face => face.Style == style && (!isNamedById1 || face.Families.Contains(family.Key, StringComparer.OrdinalIgnoreCase)));
                bool isExact = given is not null && (given.Style == style || !hasStyle || !given.Families.Contains(family.Key, StringComparer.OrdinalIgnoreCase));
                if (isExact) { if (!hasStyle) chosen++; continue; }
                wrong.Add($"{(found is null ? "none" : given is null ? "another family" : "another style")} | {family.Key} | {StyleNames[style]}: {(found is { } f ? Path.GetFileName(f.Path) + "#" + f.Index : "")}, of {string.Join(", ", family.Select(face => $"{Path.GetFileName(face.Path)}#{face.Index} {StyleNames[face.Style]} (ID 1: {string.Join("; ", face.Families.Distinct())})").Distinct())}");
            }
        Console.WriteLine($"   TIME  {asked} look-ups of installed families: {clock.Elapsed.TotalMilliseconds:0} ms");
        Console.WriteLine($"[font] {chosen} asked for a style the family has not: Windows' own choice");
        var families = new HashSet<string>(faces.SelectMany(face => face.Families.Concat(face.TypographicFamilies)), StringComparer.OrdinalIgnoreCase);
        var lost = faces.SelectMany(face => face.FullNames.Select(name => (Name: name, face.IsVariable))).Where(one => !families.Contains(one.Name) && WordFontFile.Find(one.Name) is null).Distinct().ToList();
        // A LOGFONT's name holds 31 letters, and GDI knows some fonts by a name cut there; a variable font's file has a full name for its default instance alone
        List<string> unexplained = lost.Where(one => one.Name.Length <= 31 && !one.IsVariable).Select(one => one.Name).ToList();
        Console.WriteLine($"[font] full names not found: {lost.Count(one => one.Name.Length > 31)} of more than 31 letters, {lost.Count(one => one.Name.Length <= 31 && one.IsVariable)} of variable fonts, {unexplained.Count} others: {string.Join("; ", unexplained)}");
        // Word 16 draws this one with its own font (scripts/word-font-name-probe.ps1)
        const string cutName = "Segoe UI Variable Display Semibold";
        if (families.Contains("Segoe UI Variable")) TestReport.Check(WordFontFile.Find(cutName) is not null, $"a name of more than 31 letters is asked for as Word cuts it ({cutName})");
        else Console.WriteLine($"[font] SKIP {cutName}: Segoe UI Variable is not installed");
        TestReport.Check(unexplained.Count == 0, "a full name GDI can hold is found, but a variable font's");
        wrong.Sort(StringComparer.Ordinal);      // by cause
        foreach (string one in wrong.Take(200)) Console.WriteLine("[font] " + one);      // "[": the lines Harness modes lets through
        TestReport.Check(wrong.Count == 0, $"every installed family leads to a face of its own, in the style asked for when it has one ({wrong.Count} of {asked} do not)");
    }

    private sealed record Face(string Path, int Index, int Style, List<string> Families, List<string> TypographicFamilies, List<string> FullNames, bool IsVariable);

    private static List<Face> Scan(out int files)
    {
        var found = new List<Face>();
        files = 0;
        foreach (string folder in WordFontFile.Folders())
        {
            if (!Directory.Exists(folder)) continue;
            foreach (string path in Directory.EnumerateFiles(folder))
            {
                if (Path.GetExtension(path).ToLowerInvariant() is not (".ttf" or ".otf" or ".ttc")) continue;
                files++;
                found.AddRange(FacesOf(path));
            }
        }
        return found;
    }

    private static List<Face> FacesOf(string path)
    {
        var found = new List<Face>();
        try
        {
            using FileStream stream = WordFontFile.Open(path);
            List<long> offsets = WordFontFile.FaceOffsets(stream);
            for (int index = 0; index < offsets.Count; index++)
            {
                var tables = WordFontFile.Tables(stream, offsets[index]);
                if (!tables.TryGetValue("name", out var table)) continue;
                byte[] name = WordFontFile.Read(stream, table);
                int style = tables.TryGetValue("head", out var head) ? WordFontFile.U16(WordFontFile.Read(stream, head), 44) & 3 : 0;
                found.Add(new Face(path, index, style, WordFontFile.Names(name, 1), WordFontFile.Names(name, 16), WordFontFile.Names(name, 4), tables.ContainsKey("fvar")));
            }
        }
        catch (Exception exception) when (WordFontFile.IsUnreadable(exception)) { }
        return found;
    }

    private static double Milliseconds(Action action)
    {
        var clock = Stopwatch.StartNew();
        action();
        return clock.Elapsed.TotalMilliseconds;
    }
}
