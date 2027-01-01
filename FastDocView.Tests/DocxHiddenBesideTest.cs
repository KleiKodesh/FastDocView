using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A paragraph hidden whole (its text and mark, or by its style) has no place, so the paragraphs on its two sides stand beside each other: an edit, its undo and its redo that hide it, show it, or change
/// a paragraph across it tell the blocks that are drawn otherwise. Every block not told is compared with a fresh drawing (<see cref="DocxUndoRangeTest"/>).
/// </summary>
public static class DocxHiddenBesideTest
{
    public static void Run()
    {
        TestReport.Step("Hidden paragraphs: an edit, its undo and its redo tell the blocks beside them");
        const string border = "<w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/></w:pBdr>";
        static string P(string text, string properties = "", string mark = "", string run = "")
            => $"<w:p><w:pPr>{properties}{(mark.Length > 0 ? $"<w:rPr>{mark}</w:rPr>" : "")}</w:pPr>{(text.Length > 0 ? $"<w:r>{(run.Length > 0 ? $"<w:rPr>{run}</w:rPr>" : "")}<w:t>{text}</w:t></w:r>" : "")}</w:p>";
        const string hidden = "<w:vanish/>", shown = "<w:vanish w:val=\"0\"/>", style = "<w:pStyle w:val=\"HiddenTop\"/>", character = "<w:rStyle w:val=\"HiddenText\"/>";
        (string Name, string Xml)[] states =
        [
            ("shown", P("h")), ("hidden", P("h", mark: hidden, run: hidden)), ("mark hidden", P("h", mark: hidden)), ("text hidden", P("h", run: hidden)), ("empty", P("")), ("empty, mark hidden", P("", mark: hidden)),
            ("style", P("h", style)), ("style, text shown", P("h", style, run: shown)), ("style, mark shown", P("h", style, mark: shown)), ("character style", P("h", mark: character, run: character)),
            ("bordered", P("h", border)), ("bordered hidden", P("h", border, hidden, hidden)),
        ];
        int steps = 0;
        var wrong = new List<string>();
        foreach (bool big in new[] { false, true })
        {
            string path = DocxUndoRangeTest.WriteDocument($"hidden-beside-{big}-v1.docx", 60);
            using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Update))
            {
                ZipArchiveEntry entry = zip.GetEntry("word/styles.xml")!;
                string styles;
                using (var reader = new StreamReader(entry.Open())) styles = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(zip.CreateEntry("word/styles.xml").Open(), new System.Text.UTF8Encoding(false));
                writer.Write(styles.Replace("</w:styles>", "<w:style w:type=\"paragraph\" w:styleId=\"HiddenTop\"><w:name w:val=\"Hidden top\"/><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type=\"character\" w:styleId=\"HiddenText\"><w:name w:val=\"Hidden text\"/><w:rPr><w:vanish/></w:rPr></w:style></w:styles>"));
            }
            using DocxWindowedDocument document = DocxUndoRangeTest.Opened(path, big, DocxUndoRangeTest.Fresh("hidden-beside-journals"), null);
            const int above = 13, at = 14, below = 15;
            void Follow(string what, Func<IReadOnlyList<DocxBlocksChange>?> change)
            {
                WordDocumentBlockHtml[] before = DocxUndoRangeTest.Drawn(document);
                if (change() is not { } told) { wrong.Add($"{what}: not done"); return; }
                steps++;
                if (DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(before, told), DocxUndoRangeTest.Drawn(document)) is { } difference) wrong.Add($"{what}: {difference}; told {string.Join(" ", told)}");
            }
            void Change(string what, Func<IReadOnlyList<DocxBlocksChange>?> edit)
            {
                what = $"{what} ({(big ? "over the file" : "held")})";
                Follow(what, edit);
                Follow(what + ", undo", () => { document.Undo(out DocxUndoneChange? undone); return undone?.Blocks; });
                Follow(what + ", redo", () => { document.Redo(out DocxUndoneChange? redone); return redone?.Blocks; });
                document.Undo();
            }
            Func<IReadOnlyList<DocxBlocksChange>?> Put(int block, string xml) => () => document.ApplyStepForTest(block, [(block, block, xml)]) ? document.ToldByStepForTest : null;
            Func<IReadOnlyList<DocxBlocksChange>?> Edit(int block, DocxParagraphEdit edit) => () => document.ApplyParagraphEdit(block, edit) is { Changed: true } outcome ? outcome.Told : null;
            foreach ((string name, string xml) in states)
            {
                if (!document.ApplyStepForTest(at, [(above, below, P("above", border) + xml + P("below", border))])) { wrong.Add($"{name}: not set"); continue; }
                foreach ((string other, string otherXml) in states) if (other != name) Change($"{name} to {other}", Put(at, otherXml));
                Change($"{name}: the border above taken off", Edit(above, new DocxParagraphSetFormat(above, new DocxParagraphFormat { Borders = "none" })));
                Change($"{name}: the border below taken off", Edit(below, new DocxParagraphSetFormat(below, new DocxParagraphFormat { Borders = "none" })));
                Change($"{name}: its own style", Edit(at, new DocxParagraphSetStyle(at, "heading 1")));
                if (name is not ("empty" or "empty, mark hidden")) Change($"{name}: bold", Edit(at, new DocxParagraphFormatRange(0, at, 1, new DocxRunFormat(Bold: true))));
                Change($"{name}: a letter", Edit(at, new DocxParagraphReplaceText(0, 0, "x")));
            }
            // two in a row: the one after them stands beside the one before them
            foreach ((string name, string xml) in states.Where(state => state.Name is "hidden" or "style" or "character style" or "empty, mark hidden"))
            {
                if (!document.ApplyStepForTest(at, [(above, below + 1, P("above", border) + xml + P("i", mark: hidden, run: hidden) + P("below", border))])) { wrong.Add($"two, {name}: not set"); continue; }
                Change($"two, {name}: the first shown", Put(at, P("h")));
                Change($"two, {name}: the second shown", Put(at + 1, P("i")));
                Change($"two, {name}: the border above taken off", Edit(above, new DocxParagraphSetFormat(above, new DocxParagraphFormat { Borders = "none" })));
                Change($"two, {name}: both deleted", Edit(above, new DocxParagraphReplaceRange(5, below + 1, 0, [""])));
            }
        }
        foreach (string one in wrong.Take(12)) Console.WriteLine("   " + (one.Length > 420 ? one.Substring(0, 420) : one));
        TestReport.Check(wrong.Count == 0 && steps > 800, $"{steps} steps, {wrong.Count} leave a block drawn as before that is another now: {string.Join(", ", wrong.Select(one => one.Substring(0, one.IndexOf(": block", StringComparison.Ordinal) is > 0 and var end ? end : Math.Min(one.Length, 60))).Take(60))}");
    }
}
