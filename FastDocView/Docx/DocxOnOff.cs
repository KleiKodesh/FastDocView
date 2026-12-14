namespace FastDocView.Docx;

/// <summary>
/// ST_OnOff (ECMA-376 Part 1 §17.17.4: true, false, on, off, 0, 1), read as Word documents are read in practice - as
/// LibreOffice does (sw/source/writerfilter/ooxml/OOXMLPropertySet.cxx GetBooleanValue: "true", "True", "1", "on", "On";
/// anything else off). The one rule for every on/off value read here: properties, w:customMarkFollows.
/// </summary>
public static class DocxOnOff
{
    /// <summary>A written value switched on (a missing value is the caller's: for most properties missing means on).</summary>
    public static bool IsOn(string? value) => value is "true" or "True" or "1" or "on" or "On";
}
