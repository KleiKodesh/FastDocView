using System.Text;

namespace FastDocView.Rtf;

/// <summary>
/// One note as <see cref="RtfNoteText"/> read it: its index among the parse's notes (-1: a note the parse dropped - one in a
/// field result the reader replaces), the text before and after its own mark (\chftn; <see cref="HasMark"/> false: no mark, the
/// whole text in <see cref="After"/>), the parse's label, whether its fields read the partial index, and whether it touches a
/// field (sits in one, or holds one).
/// </summary>
internal readonly record struct RtfNoteRead(int Note, string Before, string After, bool HasMark, string Label, bool IsProvisional, bool TouchesField)
{
    /// <summary>The note's text with <paramref name="label"/> at its mark, as the renderer draws it.</summary>
    public string Text(string label) => HasMark ? Before + label + After : After;
}

/// <summary>
/// A note's text as the parse reads it (no HTML): what <see cref="RtfSpanSearch"/> drops from a block - the footnote group's
/// text - with the same rules (a tab a space; paragraph / cell / row / line ends, shapes and text-box paragraphs separators;
/// \listtext skipped), and the note's label where its own mark (\chftn) is, as the renderer draws it
/// (RtfBlockHtmlRenderer.FootnoteMark). One note at a time: <see cref="Begin"/> at the group's start, <see cref="End"/> with the
/// note's index among the parse's notes and its label. A note that touches a field is reported as such: a context-free parse
/// (the index pass) does not compute field results, and a parse with a field context can number notes in replaced results
/// differently from the index - the reader takes such notes from their rendered form instead.
/// </summary>
internal sealed class RtfNoteText(Action<RtfNoteRead> onNote)
{
    private readonly StringBuilder _text = new();
    private int _markAt = -1;
    private bool _isOpen, _touchesField;

    /// <summary>The fields' context: a note whose fields read the partial index is provisional (the rendered note's IsProvisional).</summary>
    public Fields.WordFieldContext? FieldContext { get; init; }
    private bool _outerUsedIncompleteIndex;

    /// <param name="isInField">The note's group starts inside a field.</param>
    public void Begin(bool isInField)
    {
        _text.Clear();
        _markAt = -1;
        _isOpen = true;
        _touchesField = isInField;
        _outerUsedIncompleteIndex = FieldContext?.UsedIncompleteIndex == true;
        if (FieldContext is not null) FieldContext.UsedIncompleteIndex = false;
    }

    /// <summary>A field starts inside the open note.</summary>
    public void FieldStarted()
    {
        if (_isOpen) _touchesField = true;
    }

    public void Text(ReadOnlySpan<char> text, RtfParser parser)
    {
        if (!_isOpen || !parser.IsInFootnote || parser.IsInListText) return;
        foreach (char c in text)
        {
            if (c == '\t') _text.Append(' ');
            else if (c is '\r' or '\n') _text.Append('\n');
            else _text.Append(c);
        }
    }

    public void Separator(RtfParser parser)
    {
        if (_isOpen && parser.IsInFootnote) _text.Append('\n');
    }

    /// <summary>The note's own mark: its label goes here.</summary>
    public void Mark()
    {
        if (_isOpen && _markAt < 0) _markAt = _text.Length;
    }

    /// <summary>The note ended: it is handed with its index among the parse's notes and the parse's label for it.</summary>
    public void End(int noteIndex, string label)
    {
        if (!_isOpen) return;
        _isOpen = false;
        bool isProvisional = FieldContext?.UsedIncompleteIndex == true;
        if (FieldContext is not null) FieldContext.UsedIncompleteIndex = _outerUsedIncompleteIndex || isProvisional;
        string text = _text.ToString();
        onNote(_markAt < 0
            ? new RtfNoteRead(noteIndex, "", text, false, label, isProvisional, _touchesField)
            : new RtfNoteRead(noteIndex, text.Substring(0, _markAt), text.Substring(_markAt), true, label, isProvisional, _touchesField));
    }

    /// <summary>A note in a result the reader replaces is no note at all: handed as dropped (index -1), so a reader counting the
    /// block's notes by place knows its places may differ from the index's.</summary>
    public void Drop()
    {
        if (!_isOpen) return;
        _isOpen = false;
        if (FieldContext is not null) FieldContext.UsedIncompleteIndex = _outerUsedIncompleteIndex || FieldContext.UsedIncompleteIndex;
        onNote(new RtfNoteRead(-1, "", "", false, "", false, true));
    }
}
