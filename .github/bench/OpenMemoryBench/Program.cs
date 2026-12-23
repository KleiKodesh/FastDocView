using System.Collections;
using System.Diagnostics;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using FastDocView;
using FastDocView.Docx;
using FastDocView.Tests;

// generate <file> <blocks>          the harness's synthetic document (--incremental-open's)
// memory <label> <file>             at 50 % of the first open: the managed heap, then what each table of the build gives back when emptied
// time <label> <file>               one first open: open, first window, 50 % window, windows back in the scanned part, the end; one TIME line each
// digest <label> <file>             what the partial index answers (windows' html, labels, lengths, headings, sections, search), hashed at each step
const BindingFlags Hidden = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;
string mode = args[0];
if (mode == "generate") { if (!File.Exists(args[1])) SyntheticDocxGenerator.Write(args[1], int.Parse(args[2])); return; }
string label = args[1], path = args[2];

string cache = Path.Combine(Path.GetTempPath(), "open-memory-bench-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(cache);
try
{
    var policy = new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true };
    int total;                                                                          // counted by a warm-up open, sidecar deleted
    using (var warm = Open(policy))
    {
        warm.RenderBlocks(0, 40);
        total = warm.ScanAhead(int.MaxValue);
        warm.RenderBlocks(total / 2, 40);
    }
    foreach (string file in Directory.GetFiles(cache)) File.Delete(file);
    if (mode == "memory") Memory(policy, total);
    else if (mode == "time") Time(policy, total);
    else if (mode == "digest") Digest(policy, total);
}
finally { try { Directory.Delete(cache, true); } catch (IOException) { } }

DocxWindowedDocument Open(WordIndexPolicy policy) => (DocxWindowedDocument)WordWindowedDocumentOpener.Open(path, policy);

static long Heap()
{
    for (int i = 0; i < 2; i++) { GC.Collect(); GC.WaitForPendingFinalizers(); }
    return GC.GetTotalMemory(forceFullCollection: true);
}

void Memory(WordIndexPolicy policy, int total)
{
    long before = Heap();
    var document = Open(policy);
    document.RenderBlocks(0, 40);
    document.RenderBlocks(total / 10, 40);
    document.RenderBlocks(total / 2, 40);
    long now = Heap();
    long bodyBytes;
    using (FileStream file = File.OpenRead(path)) bodyBytes = DocxRandomAccessIndexBuilder.TextPartsBytes(file);
    Console.WriteLine($"MEM\t{label}\theld at 50 %\t{now - before:N0}\tlimit {bodyBytes / 8:N0}\tknown {document.KnownBlockCount:N0}");
    object builder = Field(document, "_builder")!;
    object scanner = Field(builder, "_scanner")!;
    // each table emptied for real, the heap read again: what it held, its objects included
    foreach ((object owner, string what) in new[] { (scanner, "scanner"), (Field(builder, "_anchors")!, "anchors"), (Field(builder, "_bodyCursor")!, "cursor"), (builder, "builder"), (document, "document") })
        foreach (FieldInfo field in owner.GetType().GetFields(Hidden))
        {
            if (field.FieldType.IsPrimitive || field.GetValue(owner) is not { } value) continue;
            int count = value is ICollection collection ? collection.Count : -1;
            if (value is Array) field.SetValue(owner, Array.CreateInstance(field.FieldType.GetElementType()!, new int[field.FieldType.GetArrayRank()]));
            else if (value is IDictionary dictionary) { dictionary.Clear(); value.GetType().GetMethod("TrimExcess", Type.EmptyTypes)!.Invoke(value, null); }
            else if (value is IList { IsReadOnly: false } list) { list.Clear(); value.GetType().GetProperty("Capacity")?.SetValue(value, 0); }
            else if (value.GetType() is { Namespace: "FastDocView.Docx", IsValueType: false } type && type.Name.StartsWith("DocxListLabel", StringComparison.Ordinal) && !typeof(Delegate).IsAssignableFrom(type)) field.SetValue(owner, null);
            else continue;
            value = null!;
            long after = Heap();
            if (now - after >= 50_000) Console.WriteLine($"MEM\t{label}\t{what} {field.Name}\t{now - after:N0}\t{count:N0} items");
            now = after;
        }
    Console.WriteLine($"MEM\t{label}\tleft\t{now - before:N0}");
    GC.KeepAlive(document);
}

static object? Field(object owner, string name) => owner.GetType().GetField(name, Hidden)!.GetValue(owner);

void Time(WordIndexPolicy policy, int total)
{
    var random = new Random(7);
    GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
    long allocated = GC.GetTotalAllocatedBytes(true);
    TimeSpan paused = GC.GetTotalPauseDuration();
    var watch = Stopwatch.StartNew();
    using DocxWindowedDocument document = Open(policy);
    Print("open", watch.Elapsed.TotalMilliseconds);
    document.RenderBlocks(0, 40);
    Print("open + first window", watch.Elapsed.TotalMilliseconds);
    watch.Restart();
    _ = document.SettledBlockCount;
    Print("settled count", watch.Elapsed.TotalMilliseconds);
    watch.Restart();
    document.RenderBlocks(total / 2, 40);
    Print("scan to 50 % + window", watch.Elapsed.TotalMilliseconds);
    var back = new List<double>();
    for (int i = 0; i < 60; i++)
    {
        int first = random.Next(total / 2);
        watch.Restart();
        document.RenderBlocks(first, 40);
        back.Add(watch.Elapsed.TotalMilliseconds);
    }
    back.Sort();
    Print("window back, median of 60", back[30]);
    Print("window back, worst of 60", back[59]);
    watch.Restart();
    long lengths = 0;
    for (int block = 0; block < document.KnownBlockCount; block++) lengths += document.EstimatedTextLength(block);
    Print("text lengths of the known blocks", watch.Elapsed.TotalMilliseconds);
    watch.Restart();
    document.ScanAhead(int.MaxValue);
    Print("scan to the end", watch.Elapsed.TotalMilliseconds);
    Print("allocated MB", (GC.GetTotalAllocatedBytes(true) - allocated) / 1048576.0);
    Print("gc pauses", (GC.GetTotalPauseDuration() - paused).TotalMilliseconds);
    Print("peak working set MB", Process.GetCurrentProcess().PeakWorkingSet64 / 1048576.0);
    void Print(string what, double value) => Console.WriteLine($"TIME\t{label}\t{Path.GetFileName(path)}\t{what}\t{value:0.00}");
}

void Digest(WordIndexPolicy policy, int total)
{
    using DocxWindowedDocument document = Open(policy);
    var random = new Random(11);
    void Print(string what, string text) => Console.WriteLine($"DIGEST\t{Path.GetFileName(path)}\t{what}\t{Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..16]}");
    string Window(int first) => string.Concat(document.RenderBlocks(first, 40).Select(block => $"{block.BlockIndex}|{block.Kind}|{block.IsProvisional}|{block.Html}|{string.Concat(block.Notes.Select(note => note.Number + note.Label + note.Html))}\n"));
    foreach (int percent in new[] { 0, 10, 50, 90 })
    {
        int first = (int)((long)total * percent / 100);
        Print($"{percent} % window", Window(first));
        // around the scanned edge: the last known blocks, then on past them
        Print($"{percent} % edge", Window(Math.Max(0, document.KnownBlockCount - 20)));
        for (int i = 0; i < 6; i++) Print($"{percent} % back {i}", Window(random.Next(Math.Max(1, first))));
        var table = (IDocxBlockTable)Field(document, "_blocks")!;
        var all = new StringBuilder();
        int known = document.KnownBlockCount;
        for (int block = 0; block < known; block++)
            all.Append(table.BlockStartOffset(block)).Append(' ').Append(table.BlockEndOffset(block)).Append(' ').Append((int)table.BlockKindOf(block)).Append(' ').Append(table.StyleIdOf(block)).Append(' ')
               .Append(table.ListLabelOf(block)).Append(' ').Append(table.OpenFieldsAt(block)).Append(document.IsIndexComplete ? 0 : document.EstimatedTextLength(block)).Append('\n');
        Print($"{percent} % every known block ({known:N0})", all.ToString());
        Print($"{percent} % headings", string.Join("\n", document.Headings));
        Print($"{percent} % sections", document.SettledBlockCount + string.Join("\n", document.Sections));
        Print($"{percent} % anchors, notes", string.Join("\n", document.PageAnchors) + document.NoteCounts + string.Join("\n", document.NoteReferences));
    }
    document.ScanAhead(int.MaxValue);
    using var bytes = new MemoryStream();
    document.ReadIndex(index => { index.Write(bytes); return 0; });
    Print("finished index", Convert.ToHexString(SHA256.HashData(bytes.ToArray())));
    using DocxWindowedDocument searched = Open(new WordIndexPolicy { CacheDirectory = Directory.CreateDirectory(Path.Combine(cache, "search")).FullName, ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true });
    var found = new StringBuilder();
    for (int from = 0; ;)
    {
        WordDocumentSearchBatch batch = searched.Search("9", new WordDocumentSearchOptions(), from, 20_000);
        found.Append(string.Join(",", batch.HitBlocks)).Append('|').Append(string.Join(",", batch.HitCounts)).Append('\n');
        if (batch.ReachedEnd) break;
        from = batch.NextBlock;
    }
    Print("search while building", found.ToString());
}
