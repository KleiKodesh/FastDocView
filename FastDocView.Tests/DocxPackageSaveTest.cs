using System.IO.Compression;
using System.Text;
using FastDocView.Docx;
using SeekableDeflate;

namespace FastDocView.Tests;

/// <summary>
/// The save half of editing (docs/EDITING-PLAN.md): a Word-saved .docx is written again with document.xml
/// replaced (one paragraph added at the top of the body). Checks: .NET's ZipArchive reads every entry and its
/// CRC; every other part is byte-identical to the source, raw compressed bytes included; [Content_Types].xml
/// is first; FastDocView opens the result and shows the new paragraph first; a save over a document that
/// changed since it was opened is refused and leaves no temp file.
/// </summary>
public static class DocxPackageSaveTest
{
    private const string Marker = "FDV-SAVE-CHECK-v1";

    public static void Run()
    {
        TestReport.Step("Docx package save: replaced document.xml, raw copy of other parts, Word-saved source");
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", "word-fields", "fields-v1.docx");
        if (!File.Exists(source)) { TestReport.Check(false, "fields-v1.docx present"); return; }
        string folder = Path.Combine(root, "TestOutput", "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "save-v1.docx");
        File.Copy(source, path, overwrite: true);

        byte[] originalXml;
        using (ZipArchive archive = ZipFile.OpenRead(path))
            originalXml = ReadAll(archive.GetEntry("word/document.xml")!);
        string xml = Encoding.UTF8.GetString(originalXml);
        int bodyStart = xml.IndexOf("<w:body>", StringComparison.Ordinal);
        TestReport.Check(bodyStart > 0, "source has <w:body>");
        if (bodyStart <= 0) return;
        string editedXml = xml.Insert(bodyStart + "<w:body>".Length, $"<w:p><w:r><w:t>{Marker}</w:t></w:r></w:p>");

        var info = new FileInfo(path);
        (long length, long ticks) stamp = (info.Length, info.LastWriteTimeUtc.Ticks);
        var saved = TestReport.Timed("save", () =>
            DocxPackageSave.Save(path, Replacement(editedXml), stamp.length, stamp.ticks));
        TestReport.Check(saved.Length == new FileInfo(path).Length, "save returns the new stamp");

        using (ZipArchive written = ZipFile.OpenRead(path))
        using (ZipArchive original = ZipFile.OpenRead(source))
        {
            TestReport.Check(written.Entries[0].FullName == "[Content_Types].xml", "[Content_Types].xml first");
            TestReport.Check(written.Entries.Count == original.Entries.Count, "same parts");
            bool allRead = true;
            foreach (ZipArchiveEntry entry in written.Entries)
            {
                try { ReadAll(entry); } catch (InvalidDataException) { allRead = false; }   // .NET checks each entry's CRC at its end
            }
            TestReport.Check(allRead, "every part reads with a matching CRC");
            TestReport.Check(Encoding.UTF8.GetString(ReadAll(written.GetEntry("word/document.xml")!)) == editedXml, "document.xml = the edited text");
        }

        using (FileStream sourceZip = File.OpenRead(source))
        using (FileStream writtenZip = File.OpenRead(path))
        {
            var sourceEntries = ZipEntryLocator.EnumerateEntries(sourceZip).ToDictionary(e => e.Name);
            bool rawSame = true;
            foreach (ZipEntryLocation after in ZipEntryLocator.EnumerateEntries(writtenZip))
            {
                if (after.Name == "word/document.xml") continue;
                ZipEntryLocation old = sourceEntries[after.Name];
                rawSame &= old.Crc32 == after.Crc32 && old.CompressionMethod == after.CompressionMethod
                           && RawBytes(sourceZip, old).AsSpan().SequenceEqual(RawBytes(writtenZip, after));
            }
            TestReport.Check(rawSame, "other parts copied as their raw compressed bytes");
        }

        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(1);
            string first = document.RenderBlocks(0, 1)[0].Html;
            TestReport.Check(first.Contains(Marker), "FastDocView opens the saved file; the new paragraph is first");
        }

        // A stale stamp (the document changed since it was opened) is refused; nothing left behind.
        long before = new FileInfo(path).Length;
        bool refused = false;
        try { DocxPackageSave.Save(path, Replacement(xml), stamp.length, stamp.ticks); }
        catch (WordDocumentSourceChangedException) { refused = true; }
        TestReport.Check(refused, "save over a changed document is refused");
        TestReport.Check(new FileInfo(path).Length == before, "refused save leaves the document untouched");
        TestReport.Check(!Directory.EnumerateFiles(folder, "~fdv*.tmp").Any(), "no temp file left");
    }

    private static Dictionary<string, Stream> Replacement(string documentXml)
        => new() { ["word/document.xml"] = new MemoryStream(Encoding.UTF8.GetBytes(documentXml)) };

    private static byte[] ReadAll(ZipArchiveEntry entry)
    {
        using Stream stream = entry.Open();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static byte[] RawBytes(Stream zip, ZipEntryLocation entry)
    {
        var bytes = new byte[entry.CompressedSize];
        zip.Position = entry.DataOffset;
        int filled = 0;
        while (filled < bytes.Length) filled += zip.Read(bytes, filled, bytes.Length - filled);
        return bytes;
    }
}
