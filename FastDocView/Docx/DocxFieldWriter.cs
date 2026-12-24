using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The XML of a field put into a text, for every editor that puts one in (captions, counters, references, dates, a page number in a
/// header): the five runs Word writes for a complex field (ECMA-376 Part 1 §17.16.18) - begin, code, separate, result, end - each with
/// the look of the text it stands in. LibreOffice writes the runs in the same order (sw/source/filter/ww8/docxattributeoutput.cxx
/// DocxAttributeOutput::StartField_Impl, CmdField_Impl with DoWriteCmd, CmdEndField_Impl, EndField_Impl). Ours alone: a w:rPr on the
/// begin run too, and no result run for an empty result. The result is written with the field, so that a reader that updates
/// nothing on opening shows it. No w:fldLock (StartField_Impl writes it for a fixed date): no caller needs it, a fixed date is plain text.
/// </summary>
internal static class DocxFieldWriter
{
    /// <param name="prefix">The namespace prefix of the part's elements with its colon ("w:"), or "" (<see cref="DocxEditXmlName.Prefix"/>).</param>
    /// <param name="instruction">The field's code, not escaped; it is written with one space on each side. Refused when it is blank (a field of no type) or holds a tab or a line break, which a run holds as elements of their own (CmdField_Impl writes w:tab).</param>
    /// <param name="result">What the field shows; empty: no result run.</param>
    /// <param name="runProperties">The w:rPr element of the runs, whole ("" or null: none).</param>
    public static string Complex(string prefix, string instruction, string result, string? runProperties = null)
    {
        if (string.IsNullOrWhiteSpace(instruction) || instruction.IndexOfAny(['\t', '\r', '\n']) >= 0) throw new ArgumentException("A field's code is one line of text, without tabs.", nameof(instruction));
        var xml = new StringBuilder();
        void Run(string content) => xml.Append('<').Append(prefix).Append("r>").Append(runProperties).Append(content).Append("</").Append(prefix).Append("r>");
        void Mark(string type) => Run($"<{prefix}fldChar {prefix}fldCharType=\"{type}\"/>");
        Mark("begin");
        Run($"<{prefix}instrText xml:space=\"preserve\"> {DocxEditXmlText.Escape(DocxRunEditor.ValidText(instruction.Trim()))} </{prefix}instrText>");
        Mark("separate");
        if (result.Length > 0) Run(DocxRunEditor.Pieces(prefix, DocxRunEditor.ValidText(result)));
        Mark("end");
        return xml.ToString();
    }

    /// <summary>
    /// One argument of a field's code: as it is when it is one plain word, else in quotes, where a quote and a backslash are written after a
    /// backslash: so LibreOffice reads them (sw/source/writerfilter/dmapper/DomainMapper_Impl.cxx lcl_ExtractToken), and
    /// <see cref="Fields.WordFieldInstruction"/>. Not for a SEQ name until Word has shown how it writes and reads one (scripts/word-fields-probe.ps1, "counter-names").
    /// </summary>
    public static string Argument(string text)
    {
        bool isPlain = text.Length > 0;
        foreach (char c in text) isPlain &= !char.IsWhiteSpace(c) && c is not ('"' or '\\' or '=');
        return isPlain ? text : "\"" + text.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
    }
}
