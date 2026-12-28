// EditSpeed <label> <work folder>: medians in milliseconds, one line each ("label | what | ms").
using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using FastDocView;
using FastDocView.Docx;

string label = args[0], folder = args[1];
Directory.CreateDirectory(folder);
const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";
static string Run(string text, string look = "") => $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
const string Page = "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>7</w:t></w:r></w:fldSimple>";

void Report(string what, List<double> times)
{
    times.Sort();
    Console.WriteLine($"{label,-8} | {what,-66} | {times[times.Count / 2]:0.0000} ms");
}
List<double> Times(int count, Action action)
{
    var times = new List<double>(count);
    for (int i = 0; i < count; i++)
    {
        long start = Stopwatch.GetTimestamp();
        action();
        times.Add(Stopwatch.GetElapsedTime(start).TotalMilliseconds);
    }
    return times;
}

// one paragraph's XML
string one = $"<w:p {W}>{Run("a paragraph of ordinary text with a word in it and some more words after it")}</w:p>";
string many = $"<w:p {W}>{string.Concat(Enumerable.Range(0, 60).Select(i => Run($"run number {i} ", i % 2 == 0 ? "<w:rPr><w:b/></w:rPr>" : "")))}</w:p>";
string paged = $"<w:p {W}>{Run("page ")}{Page}{Run(" of the book, with ordinary text after it")}</w:p>";
foreach ((string name, string xml, int at) in new[] { ("1 run", one, 30), ("60 runs", many, 400), ("a PAGE field", paged, 20) })
{
    Times(3000, () => DocxParagraphEditor.ReplaceText(xml, at, 0, "x"));      // warm-up
    Report($"paragraph, {name}: typed", Times(8000, () => DocxParagraphEditor.ReplaceText(xml, at, 0, "x")));
    Report($"paragraph, {name}: typed over 5", Times(8000, () => DocxParagraphEditor.ReplaceText(xml, at, 5, "x")));
}

DocxWindowedDocument Opened(string name, int count, Func<int, string> paragraph)
{
    string path = Path.Combine(folder, $"{label}{name}.docx");
    File.Delete(path);
    using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
    {
        void Entry(string name, Action<StreamWriter> write)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            write(writer);
        }
        Entry("[Content_Types].xml", w => w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>"));
        Entry("_rels/.rels", w => w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>"));
        Entry("word/document.xml", w =>
        {
            w.Write($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>");
            for (int i = 0; i < count; i++) w.Write(paragraph(i));
            w.Write("<w:sectPr/></w:body></w:document>");
        });
    }
    DocxWindowedDocument opened = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
    opened.ScanAhead(int.MaxValue);
    return opened;
}

// a document of 50,000 paragraphs, one in ten with a PAGE field, none with a link
using DocxWindowedDocument document = Opened("", 50_000, i =>
    $"<w:p>{Run($"paragraph {i} of ordinary text ", "<w:rPr><w:b/></w:rPr>")}{(i % 10 == 9 ? Page : "")}{Run("with a word in it and some more words after it")}</w:p>");
int block = 0;
void Type(int length) => document.ApplyParagraphEdit(block = (block + 7919) % 50_000, new DocxParagraphReplaceText(12, length, "x"));
Times(300, () => Type(0));
Report("50,000 paragraphs: typed in one", Times(1500, () => Type(0)));
Report("50,000 paragraphs: typed over 5 in one", Times(1500, () => Type(5)));
void Find(string query)
{
    var find = new DocxPlainFind(query, false, false);
    for (int next = 0; next < 50_000;) next = document.FindPlain(find, next, 0, 50_000, 0, int.MaxValue, 10_000).NextBlock is var to && to > next ? to : 50_000;
}
Times(5, () => Find("absent"));
Report("50,000 paragraphs: find, no match", Times(120, () => Find("absent")));
Report("50,000 paragraphs: find, a match in each", Times(120, () => Find("a word")));
var replace = new DocxParagraphReplacePlain(0, 49_999, int.MaxValue, new DocxPlainFind("a word", false, false), new DocxReplaceText("one term", false, false));
void ReplaceAll(string what, DocxWindowedDocument there, DocxParagraphReplacePlain change, int least, int rounds)
{
    var replaced = new List<double>();
    for (int i = 0; i < rounds + 10; i++)
    {
        long start = Stopwatch.GetTimestamp();
        int count = there.ApplyParagraphEdit(0, change).Replaced;
        double time = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
        if (count < least) throw new InvalidOperationException($"{count} replaced");
        if (i > 9) replaced.Add(time);
        there.Undo();
    }
    Report(what, replaced);
}
ReplaceAll("50,000 paragraphs: Replace All, 50,000 matches", document, replace, 49_000, 50);
// over paragraph ends: an empty paragraph after each other one goes (find \n+, replace with x\n)
using (DocxWindowedDocument ends = Opened("-ends", 60_000, i => i % 2 == 0 ? $"<w:p>{Run($"paragraph {i} of ordinary text with some more words after it")}</w:p>" : "<w:p/>"))
    ReplaceAll("60,000 paragraphs: Replace All over their ends, 30,000 matches", ends, new DocxParagraphReplacePlain(0, 59_999, int.MaxValue, new DocxExpressionFind(@"\n+", true, false), new DocxReplaceText(@"x\n", true, false)), 29_000, 20);

// a cut over 50,000 paragraphs (asked first, then deleted: the clipboard is written between), all of the document and a third of it, and its undo
string[] looks = ["<w:rPr><w:rFonts w:ascii=\"Arial\" w:cs=\"David\"/><w:b/><w:sz w:val=\"28\"/><w:rtl/></w:rPr>", "<w:rPr><w:i/><w:color w:val=\"FF0000\"/></w:rPr>", "", "<w:rPr><w:u w:val=\"single\"/></w:rPr>", "<w:rPr><w:rtl/></w:rPr>"];
var shapes = new (string Name, Func<int, string> Paragraph)[]
{
    ("plain", i => $"<w:p>{Run($"paragraph {i} of ordinary text with a word in it and some more words after it")}</w:p>"),
    ("formatted runs", i => $"<w:p w14:paraId=\"{i:X8}\"><w:pPr><w:pStyle w:val=\"Body\"/><w:bidi/><w:jc w:val=\"both\"/><w:rPr><w:rtl/></w:rPr></w:pPr>{string.Concat(Enumerable.Range(0, 1 + i % 5).Select(run => Run($"run {run} of {i}, some words ", looks[(i / 5 + run * (1 + i % 3)) % looks.Length])))}</w:p>"),
    ("a bookmark in each", i => $"<w:p><w:bookmarkStart w:id=\"{i}\" w:name=\"b{i}\"/>{Run($"paragraph {i} of ordinary text")}<w:bookmarkEnd w:id=\"{i}\"/>{Run(" with some more words after it")}</w:p>"),
    ("a picture in each", i => $"<w:p>{Run($"paragraph {i} of ordinary text")}<w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"360000\" cy=\"180000\"/><wp:docPr id=\"{i + 1}\" name=\"Picture {i + 1}\"/></wp:inline></w:drawing></w:r>{Run(" with some more words after it")}</w:p>"),
    ("every fourth a table", i => i % 4 == 2        // (never the first or the last of the cut)
        ? $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p>{Run($"cell {i} of ordinary text")}</w:p></w:tc><w:tc><w:p>{Run("a second cell")}</w:p></w:tc></w:tr></w:tbl>"
        : $"<w:p>{Run($"paragraph {i} of ordinary text with some more words after it")}</w:p>"),
};
foreach ((string name, Func<int, string> paragraph) in shapes)
    foreach ((string where, int count) in new[] { ("all of", 50_002), ("a third of", 150_000) })
    {
        using DocxWindowedDocument cut = Opened("-cut", count, paragraph);
        int from = (count - 50_002) / 2, to = from + 50_001;
        List<double> asked = [], deleted = [], undone = [], both = [];
        for (int i = 0; i < 14; i++)
        {
            GC.Collect();
            long start = Stopwatch.GetTimestamp();
            cut.CheckDelete(from, 3, to, 3);
            long checkedAt = Stopwatch.GetTimestamp();
            cut.ApplyParagraphEdit(from, new DocxParagraphReplaceRange(3, to, 3, [""]));
            long deletedAt = Stopwatch.GetTimestamp();
            if (cut.BlockCount > count - 50_000) throw new InvalidOperationException($"{cut.BlockCount} blocks left");
            long undo = Stopwatch.GetTimestamp();
            cut.Undo();
            double undoTime = Stopwatch.GetElapsedTime(undo).TotalMilliseconds;
            if (i < 3) continue;
            asked.Add(Stopwatch.GetElapsedTime(start, checkedAt).TotalMilliseconds);
            deleted.Add(Stopwatch.GetElapsedTime(checkedAt, deletedAt).TotalMilliseconds);
            both.Add(Stopwatch.GetElapsedTime(start, deletedAt).TotalMilliseconds);
            undone.Add(undoTime);
        }
        string what = $"cut 50,000, {where} it, {name}";
        Report($"{what}: asked", asked);
        Report($"{what}: deleted", deleted);
        Report($"{what}: asked + deleted", both);
        Report($"{what}: undo", undone);
    }
