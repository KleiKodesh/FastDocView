using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The XML of a field put into a text, for every editor that puts one in (captions, counters, references, dates, a page number in a
/// header): the five runs Word writes for a complex field (ECMA-376 Part 1 §17.16.18) - begin, code, separate, result, end - each with
/// the look of the text it stands in. LibreOffice writes the same runs (sw/source/filter/ww8/docxattributeoutput.cxx
/// DocxAttributeOutput::StartField_Impl, CmdField_Impl, EndField_Impl). The result is written with the field, so that a reader that
/// updates nothing on opening, as Word, shows it.
/// </summary>
internal static class DocxFieldWriter
{
    /// <param name="prefix">The namespace prefix of the part's elements with its colon ("w:"), or "" (<see cref="DocxEditXmlName.Prefix"/>).</param>
    /// <param name="instruction">The field's code, not escaped; it is written with one space on each side, as Word writes it.</param>
    /// <param name="result">What the field shows; empty: no result run.</param>
    /// <param name="runProperties">The w:rPr element of the runs, whole ("" or null: none).</param>
    public static string Complex(string prefix, string instruction, string result, string? runProperties = null)
    {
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
    /// backslash (ECMA-376 Part 1 §17.16.2; read back so by <see cref="Fields.WordFieldInstruction"/>).
    /// </summary>
    public static string Argument(string text)
    {
        bool isPlain = text.Length > 0;
        foreach (char c in text) isPlain &= !char.IsWhiteSpace(c) && c is not ('"' or '\\' or '=');
        return isPlain ? text : "\"" + text.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
    }
}
