using SeekableDeflate;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// --section-prescan &lt;docx...&gt;: DocxSingleSectionPrescan against the full index. Where the prescan gives a section, the index
/// must have exactly one section with the same layout, note rules and header / footer parts (the paged view lays a one-section
/// body out with it before the index is complete). Numbers only in the output.
/// </summary>
internal static class SectionPrescanTest
{
    public static void Run(IEnumerable<string> paths)
    {
        int files = 0, predicted = 0, failed = 0;
        foreach (string path in paths)
        {
            files++;
            try
            {
                using FileStream package = File.OpenRead(path);
                var parts = new DocxDocumentParts(package);
                ZipEntryLocation entry = DocxRandomAccessIndexBuilder.LocateDocumentEntry(package, parts.PartNames);
                DocxSingleSectionPrescan? prescan = DocxSingleSectionPrescan.Run(package, entry,
                    () => new DocxBodyBlockScanner(parts.CreateListLabeller().Resolve, parts.Styles.HeadingLevelOf, parts.Compatibility, parts.HeaderFooterPartOf));
                var info = new FileInfo(path);
                DocxRandomAccessIndex index = DocxRandomAccessIndexBuilder.Build(package, parts, info.Length, info.LastWriteTimeUtc.Ticks);
                if (prescan is null) continue;
                predicted++;
                bool same = index.SectionLayouts.Length == 1 && index.SectionLayouts[0].Equals(prescan.Layout)
                            && index.SectionFootnoteRules[0].Equals(prescan.FootnoteRule) && index.SectionEndnoteRules[0].Equals(prescan.EndnoteRule)
                            && index.HeaderFooterParts.SequenceEqual(prescan.HeaderFooterParts);
                if (!same) { failed++; Console.WriteLine($"   DIFF {Path.GetFileName(path)}: index sections {index.SectionLayouts.Length}"); }
            }
            catch (Exception exception) when (exception is InvalidDataException or IOException or NotSupportedException or System.Xml.XmlException)
            {
                // a file the index cannot open either: nothing to compare
            }
        }
        Console.WriteLine($"   section prescan: {files} files, {predicted} predicted one section, {failed} different from the index");
        TestReport.Check(failed == 0, "a predicted one-section layout == the index's section");
        TestReport.Check(predicted > 0, "some files predicted");
    }
}
