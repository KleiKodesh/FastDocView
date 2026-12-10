namespace FastDocView.Rtf;

/// <summary>
/// The search's sink over the same <see cref="RtfParser"/> the renderer uses, so a block is read exactly as it renders:
/// its text goes to the matcher (no HTML), paragraph / cell / row / line ends are separators, \listtext labels are
/// skipped, text-box text ({\shptxt}) is fed once between separators, and footnote groups are skipped (the block shows only their mark).
/// </summary>
internal sealed class RtfSearchTextSink : RtfSink
{
    private readonly RtfParser _parser;
    private WordDocumentSearchMatcher? _matcher;
    private readonly RtfFieldTracker _fields;

    public RtfSearchTextSink(RtfDocumentTables tables, Fields.WordFieldContext? fieldContext = null)
    {
        _parser = new RtfParser(this, tables, readsHeaderTables: false);
        _fields = new RtfFieldTracker(fieldContext, counts: true);
    }

    public void Feed(Stream file, RtfCompactBlockTable table, int blockIndex, WordDocumentSearchMatcher matcher)
        => Feed(file, table.SnapshotOf(blockIndex), table.FieldStateOf(blockIndex), table.BlockStartOffset(blockIndex), table.BlockEndOffset(blockIndex), matcher);

    /// <summary>One block from its own values (the index pass's: its group-state snapshot, the fields open at its start, its byte range) - only its bytes are read.</summary>
    public void Feed(Stream file, byte[] snapshot, string fieldState, long start, long end, WordDocumentSearchMatcher matcher)
    {
        _matcher = matcher;
        _notesInBlock = 0;
        _parser.RestoreSnapshot(snapshot);
        _fields.Restore(fieldState);
        _parser.Run(file, start, end);
        _matcher = null;
    }

    /// <summary>Set: the block's footnote groups are read as text too (<see cref="RtfNoteText"/>; a note's index = its place in the block).</summary>
    public RtfNoteText? NoteText { get; set; }
    private int _notesInBlock;

    public override void Text(ReadOnlySpan<char> text, in RtfGroupState state)
    {
        if (_parser.IsInListText) return;
        if (_parser.IsInFootnote)
        {
            if (NoteText is not null && (_parser.IsNoteInFieldInstruction || _fields.IsIdle || _fields.Shows(text))) NoteText.Text(text, _parser);
            return;
        }
        if (!_fields.IsIdle && !_fields.Shows(text)) return;
        foreach (char c in text)
        {
            if (c == '\t') _matcher!.Feed(' ');        // \tab arrives as a tab character; a space, as in the other formats
            else if (c is '\r' or '\n') _matcher!.Separator();
            else _matcher!.Feed(c);
        }
    }

    // fields: the renderer's rules (RtfFieldTracker) - codes never read, a computed result read where it shows
    public override void FieldStart(int depth)
    {
        _fields.Start(depth);
        if (_parser.IsInFootnote) NoteText?.FieldStarted();
    }
    public override void FieldModifier(RtfWord word) { if (word == RtfWord.FieldLock) _fields.Lock(); else _fields.Private(); }
    public override void FormField(Fields.WordFormFieldState state) => _fields.Form(state);
    public override void FieldInstruction(string instruction) => _fields.Instruction(instruction);
    public override void FieldResultStart() => Feed(_fields.ResultStart(out _));
    public override void GroupClosed(int depth) { if (!_fields.IsIdle) _fields.GroupClosed(depth, (output, _) => Feed(output)); }

    private void Feed(Fields.WordFieldOutput output)
    {
        if (output is not { Text: { } text, IsSearchable: true } || _parser.IsInListText) return;
        if (_parser.IsInFootnote) { NoteText?.Text(text.AsSpan(), _parser); return; }
        _matcher!.Feed(text.AsSpan());
    }

    public override bool WantsMath => true;

    /// <summary>An equation's text, as the renderer shows it (RtfBlockHtmlRenderer.Equation).</summary>
    public override void Equation(byte[] group, in RtfGroupState state)
    {
        if (_parser.IsInListText) return;
        if (!_parser.IsNoteInFieldInstruction && !_fields.IsIdle && !_fields.ResultShowsHere) return;     // inside a code or a replaced result: not shown
        if (RtfOfficeMath.ToOmml(group, state.CodePage, _ => null) is not { } equation) return;
        if (_parser.IsInFootnote) { NoteText?.Text(Html.WordOfficeMathHtml.SearchText(equation).AsSpan(), _parser); return; }
        DocBinary.DocBinaryParagraphHtmlRenderer.FeedEquationText(equation, _matcher!);
    }

    public override bool WantsObjects => true;

    /// <summary>An embedded chart's texts, as the renderer draws them (RtfBlockHtmlRenderer.Object).</summary>
    public override void Object(byte[] group, in RtfGroupState state)
    {
        if (_parser.IsInListText) return;
        if (!_parser.IsNoteInFieldInstruction && !_fields.IsIdle && !_fields.ResultShowsHere) return;
        if (RtfObjectChart.Read(group) is not { } found) return;
        if (_parser.IsInFootnote)
        {
            if (NoteText is { } notes) foreach (string text in found.Chart.Texts()) { notes.Separator(_parser); notes.Text(text.AsSpan(), _parser); notes.Separator(_parser); }
            return;
        }
        foreach (string text in found.Chart.Texts()) { _matcher!.Separator(); _matcher.Feed(text.AsSpan()); _matcher.Separator(); }
    }

    public override void ParagraphEnd(in RtfGroupState state, bool isSectionEnd) { _matcher!.Separator(); NoteText?.Separator(_parser); }
    public override void CellEnd(in RtfGroupState state, bool isNested) { _matcher!.Separator(); NoteText?.Separator(_parser); }
    public override void RowEnd(in RtfGroupState state, bool isNested) { _matcher!.Separator(); NoteText?.Separator(_parser); }
    public override void Break(RtfWord word, in RtfGroupState state) { _matcher!.Separator(); NoteText?.Separator(_parser); }
    // a note in a field's code draws no mark in the text (Word draws none; an EQ places it inside its drawing): no separator
    // nor for one gone with a replaced result (RtfFieldTracker.IsInReplacedResult: not numbered, not listed)
    public override void FootnoteStart()
    {
        if (!_parser.IsNoteInFieldInstruction && !_fields.IsInReplacedResult) _matcher!.Separator();
        NoteText?.Begin(isInField: !_fields.IsIdle || _parser.IsNoteInFieldInstruction);
    }
    public override void FootnoteMark(in RtfGroupState state) { if (_parser.IsInFootnote) NoteText?.Mark(); }
    public override void ShapeStart(in RtfGroupState state) { _matcher!.Separator(); NoteText?.Separator(_parser); }
    public override void ShapeEnd(RtfShapePlacement shape, in RtfGroupState state) { _matcher!.Separator(); NoteText?.Separator(_parser); }
    public override void TextBoxParagraphEnd(in RtfGroupState state) { _matcher!.Separator(); NoteText?.Separator(_parser); }
    public override void FootnoteEnd(bool isEndnote)
    {
        if (!_parser.IsNoteInFieldInstruction && !_fields.IsInReplacedResult) _matcher!.Separator();
        // a note gone with a replaced result is no note (the index neither numbers nor lists it)
        if (!_parser.IsNoteInFieldInstruction && _fields.IsInReplacedResult) NoteText?.Drop();
        else NoteText?.End(_notesInBlock++, "");
    }
}
