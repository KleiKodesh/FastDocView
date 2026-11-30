namespace FastDocView.DocBinary;

/// <summary>
/// Footnotes and endnotes of a .doc ([MS-DOC] §2.8.10 PlcffndRef / §2.8.11 PlcffndTxt and the
/// endnote twins): where each reference sits in the main text (CP), whether it is auto-numbered
/// (FRD.nAuto ≠ 0) and its number, and the CP range of its text in the footnote or endnote story.
/// The tables are small (8 bytes per note), so they are read whole at open.
/// </summary>
public sealed class DocBinaryNoteReferences
{
    public readonly record struct NoteReference(int ReferenceCp, WordDocumentNoteKind Kind, int Number, int TextStartCp, int TextEndCp);

    /// <summary>All references of both kinds, sorted by <see cref="NoteReference.ReferenceCp"/>.</summary>
    public NoteReference[] References { get; private set; }

    public int FootnoteCount { get; private set; }
    public int EndnoteCount { get; private set; }

    public DocBinaryNoteReferences(Stream tableStream, DocBinaryFileInformationBlock fib)
    {
        var references = new List<NoteReference>();
        FootnoteCount = Read(tableStream, fib.FootnoteReferences, fib.FootnoteTexts, fib.FootnoteStoryStart, WordDocumentNoteKind.Footnote, references);
        EndnoteCount = Read(tableStream, fib.EndnoteReferences, fib.EndnoteTexts, fib.EndnoteStoryStart, WordDocumentNoteKind.Endnote, references);
        references.Sort((a, b) => a.ReferenceCp.CompareTo(b.ReferenceCp));
        References = references.ToArray();
    }

    /// <summary>
    /// Drops the references inside a saved field result Word's print replaces (a recomputed DATE ...): Word 16 prints no mark and
    /// neither numbers nor lists such a note (note-in-field-v1: notes i - iii are A, C, E); the others are numbered again.
    /// </summary>
    public void DropInReplacedResults(Func<int, bool> isInReplacedResult)
    {
        if (References.Length == 0) return;
        var kept = new List<NoteReference>(References.Length);
        foreach (NoteReference reference in References) if (!isInReplacedResult(reference.ReferenceCp)) kept.Add(reference);
        if (kept.Count == References.Length) return;
        int footnotes = 0, endnotes = 0;
        for (int i = 0; i < kept.Count; i++)
        {
            if (kept[i].Number == 0) continue;
            kept[i] = kept[i] with { Number = kept[i].Kind == WordDocumentNoteKind.Footnote ? ++footnotes : ++endnotes };
        }
        References = kept.ToArray();
        FootnoteCount = kept.Count(r => r.Kind == WordDocumentNoteKind.Footnote);
        EndnoteCount = kept.Count - FootnoteCount;
    }

    /// <summary>The sections' note numbering (by main-text CP); set once at open, before anything renders.</summary>
    public WordDocumentNoteNumbering Numbering { get; set; } = WordDocumentNoteNumbering.Defaults;

    /// <summary>The label Word prints for a note: its section's format, start and restart (sprmSNfcFtnRef / sprmSNFtn / sprmSRncFtn ...).</summary>
    public string Label(NoteReference reference)
        => Numbering.Label(reference.Kind, reference.Number, reference.ReferenceCp, NotesBefore);

    /// <summary>Auto-numbered notes of a kind before a CP: the last such reference's running number.</summary>
    private int NotesBefore(WordDocumentNoteKind kind, int cp)
    {
        for (int i = LowerBound(cp) - 1; i >= 0; i--)
            if (References[i].Kind == kind && References[i].Number > 0) return References[i].Number;
        return 0;
    }

    /// <summary>The reference at exactly this main-text CP, if any.</summary>
    public NoteReference? At(int cp)
    {
        int index = LowerBound(cp);
        return index < References.Length && References[index].ReferenceCp == cp ? References[index] : null;
    }

    /// <summary>References with ReferenceCp in [cpStart, cpEnd).</summary>
    public ReadOnlySpan<NoteReference> InRange(int cpStart, int cpEnd)
    {
        int first = LowerBound(cpStart), last = LowerBound(cpEnd);
        return References.AsSpan(first, last - first);
    }

    private int LowerBound(int cp)
    {
        int low = 0, high = References.Length;
        while (low < high)
        {
            int middle = (low + high) / 2;
            if (References[middle].ReferenceCp < cp) low = middle + 1; else high = middle;
        }
        return low;
    }

    private static int Read(Stream tableStream, (uint offset, uint length) referencePlc, (uint offset, uint length) textPlc,
                            int storyStart, WordDocumentNoteKind kind, List<NoteReference> into)
    {
        // PlcffndRef: (n + 1) CPs then n FRDs (2 bytes) → n = (lcb - 4) / 6.
        if (referencePlc.length < 10 || textPlc.length < 8) return 0;
        // Outside the table stream: no notes of this kind (LibreOffice: an empty PLCF).
        if (DocBinaryStructureReader.TryRead(tableStream, referencePlc) is not { } referenceBytes
            || DocBinaryStructureReader.TryRead(tableStream, textPlc) is not { } textBytes) return 0;
        int frdsAt = (int)((referencePlc.length - 4) / 6 + 1) * 4;
        // CPs out of order end each PLC (LibreOffice TruncToSortedRange).
        int count = DocBinaryStructureReader.SortedEntryCount(i => BitConverter.ToInt32(referenceBytes, i * 4), (int)((referencePlc.length - 4) / 6));
        int textCpCount = DocBinaryStructureReader.SortedEntryCount(i => BitConverter.ToInt32(textBytes, i * 4), textBytes.Length / 4 - 1) + 1;
        int autoNumber = 0;
        for (int i = 0; i < count; i++)
        {
            int referenceCp = BitConverter.ToInt32(referenceBytes, i * 4);
            short nAuto = BitConverter.ToInt16(referenceBytes, frdsAt + i * 2);
            int number = nAuto != 0 ? ++autoNumber : 0;
            int textStart = i < textCpCount ? BitConverter.ToInt32(textBytes, i * 4) : 0;
            int textEnd = i + 1 < textCpCount ? BitConverter.ToInt32(textBytes, (i + 1) * 4) : textStart;
            into.Add(new NoteReference(referenceCp, kind, number, storyStart + textStart, storyStart + textEnd));
        }
        return count;
    }
}
