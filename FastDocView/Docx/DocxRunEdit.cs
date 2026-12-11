namespace FastDocView.Docx;

/// <summary>
/// One edit to a paragraph's runs (docs/EDITING-PLAN.md). A run is addressed by its position among the
/// paragraph's direct <c>w:r</c> children; offsets count the run's text as <see cref="DocxRunEditor.RunTexts"/>
/// gives it (<c>w:t</c> characters, a tab as '\t', a break as '\n').
/// </summary>
public abstract record DocxRunEdit(int RunIndex);

/// <summary>Inserts <paramref name="Text"/> at <paramref name="Offset"/>; '\t' becomes a tab, '\n' a line break.</summary>
public sealed record DocxRunInsertText(int RunIndex, int Offset, string Text) : DocxRunEdit(RunIndex);

/// <summary>Deletes <paramref name="Length"/> characters from <paramref name="Offset"/> (tabs and breaks included).</summary>
public sealed record DocxRunDeleteText(int RunIndex, int Offset, int Length) : DocxRunEdit(RunIndex);

/// <summary>Splits the run at <paramref name="Offset"/> into two runs with the same properties.</summary>
public sealed record DocxRunSplit(int RunIndex, int Offset) : DocxRunEdit(RunIndex);

/// <summary>
/// Replaces the run's properties with <paramref name="PropertiesXml"/>: the inner XML of its <c>w:rPr</c>
/// (same namespace prefix as the document), or null to remove them.
/// </summary>
public sealed record DocxRunSetProperties(int RunIndex, string? PropertiesXml) : DocxRunEdit(RunIndex);

/// <summary>An edit the editor does not make, because the place holds structure it does not model yet (fields, tracked changes, ...).</summary>
public sealed class DocxEditRefusedException(string message) : InvalidOperationException(message);

/// <summary>Keeping this version over a changed file was refused: its other parts changed too, or it is a big document.</summary>
public sealed class DocxOverwriteRefusedException(string message) : InvalidOperationException(message);
