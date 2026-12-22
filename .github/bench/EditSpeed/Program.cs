// EditSpeed <label> <work folder>: medians in milliseconds, one line each ("label | what | ms").
using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using FastDocView;
using FastDocView.Docx;

string label = args[0], folder = args[1];
Directory.CreateDirectory(folder);
const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
static string Run(string text, string look = "") => $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
const string Page = "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>7</w:t></w:r></w:fldSimple>";

void Report(string what, List<double> times)
{
    times.Sort();
    Console.WriteLine($"{label,-8} | {what,-52} | {times[times.Count / 2]:0.0000} ms");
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

// a document of 50,000 paragraphs, one in ten with a PAGE field, none with a link
string path = Path.Combine(folder, label + ".docx");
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
        for (int i = 0; i < 50_000; i++)
            w.Write($"<w:p>{Run($"paragraph {i} of ordinary text ", "<w:rPr><w:b/></w:rPr>")}{(i % 10 == 9 ? Page : "")}{Run("with a word in it and some more words after it")}</w:p>");
        w.Write("<w:sectPr/></w:body></w:document>");
    });
}
using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
document.ScanAhead(int.MaxValue);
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
var replace = new DocxParagraphReplacePlain(0, 49_999, int.MaxValue, new DocxPlainFind("a word", false, false), 6, "one term");
var replaced = new List<double>();
for (int i = 0; i < 60; i++)
{
    long start = Stopwatch.GetTimestamp();
    int count = document.ApplyParagraphEdit(0, replace).Replaced;
    double time = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
    if (count < 49_000) throw new InvalidOperationException($"{count} replaced");
    if (i > 9) replaced.Add(time);
    document.Undo();
}
Report("50,000 paragraphs: Replace All, 50,000 matches", replaced);
