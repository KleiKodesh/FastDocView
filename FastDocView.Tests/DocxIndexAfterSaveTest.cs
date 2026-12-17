using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Step 4 of editing (docs/EDITING-PLAN.md): after a save in sidecar mode the saved file's index is made from the old
/// one (new checkpoints, shifted positions, edited blocks' facts read again) and stored as the sidecar. Checks, on a
/// synthetic document big enough for many checkpoints and anchors: the reopen uses that sidecar (no rebuild), and it
/// agrees with a full index of the same saved file - block count, end offset, text-length totals, headings, notes, and
/// the HTML of the edited blocks and a sample of the others.
/// </summary>
public static class DocxIndexAfterSaveTest
{
    private const string Inserted = "FDV-INDEX-AFTER-SAVE-v1 inserted text that changes the length";

    public static void Run()
    {
        TestReport.Step("Docx index after save: rebased sidecar = full rebuild, reopen without a rescan");
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string folder = Path.Combine(root, "TestOutput", "index-after-save");
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "rebase-v1.docx");
        SyntheticDocxGenerator.Write(path, 80000);
        AddSavedPageBreak(path);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(folder, "cache") };

        var edited = new List<int>();
        var inserted = new List<int>();
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.Index.Checkpoints.Count > 3 && document.Index.Anchors.Length > 3, "document spans several checkpoints and anchors");
            foreach (int near in new[] { 3, document.BlockCount / 3, document.BlockCount / 2, document.BlockCount - 50 })
            {
                int block = EditableParagraphFrom(document, near);
                if (block < 0 || edited.Contains(block)) continue;
                document.ApplyEdit(block, new DocxRunInsertText(0, 0, Inserted));
                edited.Add(block);
                inserted.Add(block);
            }
            int heading = document.Index.Headings.Select(h => h.BlockIndex).FirstOrDefault(b => !edited.Contains(b) && Editable(document, b), -1);
            if (heading >= 0) { document.ApplyEdit(heading, new DocxRunInsertText(0, 0, "Edited ")); edited.Add(heading); }
            int deleteFrom = EditableParagraphFrom(document, document.BlockCount / 4);
            if (deleteFrom >= 0 && !edited.Contains(deleteFrom) && document.RunTexts(deleteFrom)[0].Length > 3)
            {
                document.ApplyEdit(deleteFrom, new DocxRunDeleteText(0, 0, 3));
                edited.Add(deleteFrom);
            }
            // Text deleted before a saved page break: the break is now at its block's start (a fact the index records).
            int pageBreak = Enumerable.Range(0, document.BlockCount).FirstOrDefault(b => !edited.Contains(b) && Editable(document, b)
                                                                                          && document.RunTexts(b)[0].StartsWith(PageBreakText, StringComparison.Ordinal), -1);
            TestReport.Check(pageBreak >= 0 && document.Index.PageAnchors.Any(p => p.BlockIndex == pageBreak && !p.IsAtBlockStart), "paragraph with text before a saved page break found");
            if (pageBreak >= 0) { document.ApplyEdit(pageBreak, new DocxRunDeleteText(0, 0, PageBreakText.Length)); edited.Add(pageBreak); }
            TestReport.Check(edited.Count >= 4, $"{edited.Count} blocks edited (insert, delete{(heading >= 0 ? ", a heading" : "")})");
            TestReport.Timed("save + index update", () => document.SaveEdits());
        }

        string sidecar = policy.IndexPathFor(path);
        byte[] sidecarBytes = File.ReadAllBytes(sidecar);
        using DocxWindowedDocument reopened = TestReport.Timed("reopen on the updated sidecar", () => DocxWindowedDocument.Open(path, policy));
        TestReport.Check(File.ReadAllBytes(sidecar).AsSpan().SequenceEqual(sidecarBytes), "reopen used the updated sidecar (no rebuild)");

        string copy = Path.Combine(folder, "rebase-v1-fresh.docx");
        File.Copy(path, copy);
        using DocxWindowedDocument fresh = DocxWindowedDocument.Open(copy, policy);
        fresh.ScanAhead(int.MaxValue);
        reopened.ScanAhead(int.MaxValue);

        DocxRandomAccessIndex a = reopened.Index, b = fresh.Index;
        TestReport.Check(a.BlockCount == b.BlockCount && a.BodyEndOffset == b.BodyEndOffset, "block count and body end = full rebuild");
        TestReport.Check(a.BlockStarts is { } ownStarts && b.BlockStarts is { } freshStarts && ownStarts.Count == freshStarts.Count
                         && Enumerable.Range(0, ownStarts.Count).All(block => ownStarts.Start(block) == freshStarts.Start(block)), "every block's start = full rebuild");
        TestReport.Check(a.TextLengthGroupTotals.SequenceEqual(b.TextLengthGroupTotals), "text-length totals = full rebuild");
        TestReport.Check(a.Headings.Select(h => (h.BlockIndex, h.Level, h.Text)).SequenceEqual(b.Headings.Select(h => (h.BlockIndex, h.Level, h.Text))), "headings = full rebuild");
        TestReport.Check(a.PageAnchors.SequenceEqual(b.PageAnchors) && a.PageAnchors.Any(p => p.IsAtBlockStart), "saved page breaks = full rebuild (the edited one now at its block's start)");
        TestReport.Check(a.NoteReferences.SequenceEqual(b.NoteReferences) && a.BookmarkBlocks.SequenceEqual(b.BookmarkBlocks), "notes and bookmarks = full rebuild");
        TestReport.Check(a.Checkpoints.Count == b.Checkpoints.Count
                         && a.Checkpoints.Zip(b.Checkpoints, (x, y) => x.UncompressedOffset == y.UncompressedOffset && x.CompressedBytePosition == y.CompressedBytePosition).All(same => same),
                         "checkpoints = full rebuild");

        var sample = edited.Concat(Enumerable.Range(0, a.BlockCount).Where(i => i % 211 == 0)).Concat(edited.Select(e => e + 1).Where(e => e < a.BlockCount)).Distinct().OrderBy(i => i).ToList();
        bool sameHtml = sample.All(block => reopened.RenderBlocks(block, 1)[0].Html == fresh.RenderBlocks(block, 1)[0].Html);
        TestReport.Check(sameHtml, $"HTML of {sample.Count} blocks (edited ones included) = full rebuild");
        TestReport.Check(inserted.All(block => reopened.RenderBlocks(block, 1)[0].Html.Contains("FDV-INDEX-AFTER-SAVE-v1")), "edits shown after reopen");
    }

    private const string PageBreakText = "abc";

    /// <summary>Gives the first plain paragraph past the middle of the body "abc" + a saved page break (w:lastRenderedPageBreak) before its text.</summary>
    private static void AddSavedPageBreak(string path)
    {
        string xml;
        using (var archive = System.IO.Compression.ZipFile.OpenRead(path))
        using (var reader = new StreamReader(archive.GetEntry("word/document.xml")!.Open(), System.Text.Encoding.UTF8))
            xml = reader.ReadToEnd();
        const string plain = "<w:p><w:r><w:t xml:space=\"preserve\">";
        int at = xml.IndexOf(plain, xml.Length / 2, StringComparison.Ordinal);
        // a body paragraph, not one in a table cell (the editor edits body paragraphs)
        while (xml.LastIndexOf("<w:tbl>", at, StringComparison.Ordinal) > xml.LastIndexOf("</w:tbl>", at, StringComparison.Ordinal))
            at = xml.IndexOf(plain, at + plain.Length, StringComparison.Ordinal);
        xml = xml.Substring(0, at) + $"<w:p><w:r><w:t>{PageBreakText}</w:t><w:lastRenderedPageBreak/><w:t xml:space=\"preserve\">" + xml.Substring(at + plain.Length);
        var info = new FileInfo(path);
        DocxPackageSave.Save(path, new Dictionary<string, Stream> { ["word/document.xml"] = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml)) },
                             info.Length, info.LastWriteTimeUtc.Ticks);
    }

    private static int EditableParagraphFrom(DocxWindowedDocument document, int from)
    {
        for (int block = Math.Max(0, from); block < document.BlockCount; block++)
            if (Editable(document, block)) return block;
        return -1;
    }

    private static bool Editable(DocxWindowedDocument document, int block)
    {
        try
        {
            IReadOnlyList<string> runs = document.RunTexts(block);
            return runs.Count > 0 && runs[0].Length > 0;
        }
        catch (DocxEditRefusedException) { return false; }
    }
}
