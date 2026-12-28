namespace FastDocView.Docx;

/// <summary>
/// A place outside the body an undo step may set: a whole part (<paramref name="Element"/> null), or one element directly under a part's root,
/// by its local name and, when it is one of many, the value of a key attribute (its local name): w:comment by w:id. Without a key attribute it
/// is the only one of its name: a setting of settings.xml.
/// </summary>
internal readonly record struct DocxPartKey(string PartName, string? Element = null, string? Attribute = null, string? Value = null)
{
    public bool IsElement => Element is not null;
}

/// <summary>How a part belongs to the document: its relationship from the main part (<paramref name="OwnsRelationship"/> false: one the file had, its
/// target missing) and its content type.</summary>
internal sealed record DocxPartRegistration(string RelationshipId, string RelationshipType, string Target, string ContentType, bool OwnsRelationship = true);

/// <summary>
/// The parts and elements one undo step sets (<c>DocxWindowedDocument.StepLocked</c>). Nothing is read or changed until the step is made.
/// </summary>
internal sealed class DocxStepParts
{
    internal readonly record struct Request(DocxPartKey Key, string? Text, DocxPartRegistration? Registration = null);

    internal List<Request> Requests { get; } = [];
    /// <summary>The settings, their part's name not known here.</summary>
    internal List<(string Name, string? Xml)> Settings { get; } = [];

    /// <summary>The relationship ids taken, read once a step (null: not yet), and the numbers below which every name and id is taken.</summary>
    internal HashSet<string>? TakenIds { get; set; }
    internal Dictionary<string, int> NextNumbers { get; } = new(StringComparer.Ordinal);

    public bool IsEmpty => Requests.Count == 0 && Settings.Count == 0;

    /// <summary>A setting: a whole child element of w:settings (its namespace declared on it), put where CT_Settings' order puts it; null: none.</summary>
    public DocxStepParts SetSetting(string name, string? xml)
    {
        Settings.Add((name, xml));
        return this;
    }

    /// <summary>
    /// An element directly under a part's root, found by its local name and the value of its key attribute (local name): replaced where it stands, or
    /// put after the part's last one; null: taken out (an undo puts it back where it stood). Only it is held, never the part.
    /// </summary>
    public DocxStepParts SetElement(string partName, string elementName, string keyAttribute, string keyValue, string? xml) =>
        Set(new DocxPartKey(partName, elementName, keyAttribute, keyValue), xml);

    /// <summary>A part's whole new text (its XML declaration with it); the step keeps the range that changed. A part's own relationships part
    /// (word/_rels/header1.xml.rels) may be made so too; any other new part is made by <c>DocxWindowedDocument.AddPartLocked</c>.</summary>
    public DocxStepParts SetText(string partName, string text) => Set(new DocxPartKey(partName), text ?? throw new ArgumentNullException(nameof(text)));

    /// <summary>A part taken out, with its relationship from the main part, its content type and its own relationships part.</summary>
    public DocxStepParts Remove(string partName) => Set(new DocxPartKey(partName), null);

    /// <summary>A new part (<c>DocxWindowedDocument.AddPartLocked</c> finds its name and relationship).</summary>
    internal void Add(string partName, string text, DocxPartRegistration registration) => Requests.Add(new Request(new DocxPartKey(partName), text, registration));

    private DocxStepParts Set(DocxPartKey key, string? text)
    {
        Requests.Add(new Request(key, text));
        return this;
    }
}

internal sealed partial class DocxLiveBody
{
    /// <summary>
    /// A part or an element set by a change. Characters [<paramref name="Start"/>, + <paramref name="Removed"/>) became <paramref name="Inserted"/>;
    /// null: there was / is none (an element is always set whole). <paramref name="Registration"/>: how a part made or taken out belongs to the document.
    /// </summary>
    internal readonly record struct PartChange(DocxPartKey Key, int Start, string? Removed, string? Inserted, DocxPartRegistration? Registration = null)
    {
        public PartChange Inverted => this with { Removed = Inserted, Inserted = Removed };

        /// <summary>The text after this change of <paramref name="text"/>.</summary>
        public string? Apply(string? text)
        {
            if (Key.IsElement || Removed is null || Inserted is null) return Inserted;
            return text!.Substring(0, Start) + Inserted + text.Substring(Start + Removed.Length);
        }

        /// <summary>The change that makes <paramref name="after"/> of <paramref name="before"/>: only the range that differs is kept.</summary>
        public static PartChange Between(DocxPartKey key, string? before, string? after, DocxPartRegistration? registration = null)
        {
            if (key.IsElement || before is null || after is null) return new PartChange(key, 0, before, after, registration);
            int start = 0, shorter = Math.Min(before.Length, after.Length);
            while (start < shorter && before[start] == after[start]) start++;
            int tail = 0;
            while (tail < shorter - start && before[before.Length - 1 - tail] == after[after.Length - 1 - tail]) tail++;
            return new PartChange(key, start, before.Substring(start, before.Length - start - tail), after.Substring(start, after.Length - start - tail), registration);
        }
    }

    /// <summary>
    /// A part or element this history touches: as it stands (<paramref name="Now"/>) and as the file has it (null: none).
    /// <paramref name="After"/>, <paramref name="IsFirst"/>: where an element stood among its kind, for one put back.
    /// <paramref name="IsSetOutside"/>: set outside undo, so the undo stack does not tell whether it is saved.
    /// <paramref name="TextForElements"/>: a part the file lacks that is there only as long as an element of it is, this its text without them (settings.xml).
    /// </summary>
    internal sealed record HeldPart(string? Now, string? InFile, DocxPartRegistration? Registration = null, string? After = null, bool IsFirst = false, bool IsSetOutside = false, string? TextForElements = null);

    private Dictionary<DocxPartKey, HeldPart> _parts = [];
    /// <summary>The held parts by the relationship that names them; null: a registration may have come or gone since, made again when asked.</summary>
    private Dictionary<string, string>? _partOfRelationship;

    /// <summary>The parts and elements this history touches. They outlive a save, as the steps that set them do.</summary>
    public IReadOnlyDictionary<DocxPartKey, HeldPart> Parts => _parts;

    /// <summary>Holds a part or element as the file has it, before its first change.</summary>
    public void Hold(DocxPartKey key, HeldPart part)
    {
        if (_parts.ContainsKey(key)) return;
        _parts[key] = part;
        _partOfRelationship = null;
    }

    /// <summary>The parts this history made or took out, undone ones too: their names and relationship ids are never given out again.</summary>
    public IEnumerable<(string PartName, DocxPartRegistration Registration)> Registrations() =>
        _parts.Where(part => part.Value.Registration is not null).Select(part => (part.Key.PartName, part.Value.Registration!));

    /// <summary>The part made or taken out by an edit (undone ones too) that a relationship of the document names; null: none.</summary>
    public string? PartOfRelationship(string relationshipId)
    {
        if (_partOfRelationship is null)
        {
            _partOfRelationship = new(StringComparer.Ordinal);
            foreach ((string partName, DocxPartRegistration registration) in Registrations()) _partOfRelationship[registration.RelationshipId] = partName;
        }
        return _partOfRelationship.TryGetValue(relationshipId, out string? found) ? found : null;
    }

    /// <summary>Each key value of an element this history touched, undone ones too: an id given out is not given again.</summary>
    public IEnumerable<string> KeyValuesInHistory(string partName, string element) =>
        _parts.Keys.Where(key => key.PartName == partName && key.Element == element && key.Value is not null).Select(key => key.Value!);

    /// <summary>
    /// A change of parts alone (no body byte): an undo step of its own, or one change of the open step. Every key is held already (<see cref="Hold"/>).
    /// <paramref name="continuesStep"/>: joins the last step when that one set the same parts at the same block, nothing undone since (typing in a comment).
    /// </summary>
    public void PushParts(PartChange[] changes, int caretBlock, bool continuesStep, bool keepRedo = false)
    {
        PartChange[]? joined = continuesStep ? JoinedWithLast(changes, caretBlock) : null;
        SetParts(changes);
        if (joined is not null)
        {
            Splice last = _undo.Pop();
            _undo.Push(last with { Id = _nextId++, Parts = joined });
            _joinedStep = last;
            _joinedNothingBefore = false;
            _clearedRedo = null;
            return;
        }
        Pushed(new Splice(0, DocxPieceRun.Empty, DocxPieceRun.Empty, caretBlock, _nextId, Parts: changes), keepRedo);
    }

    /// <summary>The last step and <paramref name="changes"/> as one; null when they do not go on from it.</summary>
    private PartChange[]? JoinedWithLast(PartChange[] changes, int caretBlock)
    {
        if (_joinsNothing || _openStep != 0 || _redo.Count > 0 || TopId == _savedId || TopId < JournalFromId || NextUndo is not { ChangesPartsOnly: true, Group: 0 } last || last.CaretBlock != caretBlock
            || last.Parts!.Length != changes.Length) return null;
        var joined = new PartChange[changes.Length];
        for (int i = 0; i < joined.Length; i++)
        {
            PartChange change = changes[i];
            if (last.Parts[i].Key != change.Key) return null;       // the same command names them in the same order
            string? now = _parts[change.Key].Now;
            joined[i] = PartChange.Between(change.Key, last.Parts[i].Inverted.Apply(now), change.Apply(now), change.Registration ?? last.Parts[i].Registration);
        }
        return joined;
    }

    private void SetParts(PartChange[]? changes)
    {
        foreach (PartChange change in changes ?? [])
        {
            HeldPart held = _parts[change.Key];
            _parts[change.Key] = held with { Now = change.Apply(held.Now), Registration = change.Registration ?? held.Registration };
            if (change.Registration is not null) _partOfRelationship = null;
            FollowElements(change.Key);
        }
    }

    /// <summary>
    /// An element set with no undo step (LibreOffice DocumentRedlineManager::SetRedlineFlags: SetModified, no undo object): undo and redo go on past it and never
    /// set it back, typing after it is a step of its own. Returns what takes it back (its journal record could not be written).
    /// </summary>
    public Action SetOutsideUndo(DocxPartKey key, string? xml, DocxPartRegistration? registration = null)
    {
        (HeldPart before, bool joinedNothing) = (_parts[key], _joinsNothing);
        _parts[key] = before with { Now = xml, IsSetOutside = true, Registration = registration ?? before.Registration };
        _partOfRelationship = null;
        _joinsNothing = true;
        FollowElements(key);
        return () =>
        {
            (_parts[key], _joinsNothing, _partOfRelationship) = (before, joinedNothing, null);
            FollowElements(key);
        };
    }

    /// <summary>After a change of an element: its part, when it is one that is there only for its elements, comes with the first and goes with the last.</summary>
    private void FollowElements(DocxPartKey element)
    {
        var whole = new DocxPartKey(element.PartName);
        if (!element.IsElement || !_parts.TryGetValue(whole, out HeldPart? part) || part.TextForElements is null) return;
        bool isNeeded = _parts.Any(other => other.Key.IsElement && other.Key.PartName == element.PartName && other.Value.Now is not null);
        _parts[whole] = part with { Now = isNeeded ? part.TextForElements : null };
    }

    /// <summary>The next change begins a step of its own, whatever it asks.</summary>
    private bool _joinsNothing;
    /// <summary>The same as it was before the last change, for <see cref="TakeBackLast"/>.</summary>
    private bool _joinedNothingBefore;

    /// <summary>Something set outside undo is not as the file has it.</summary>
    private bool HasPartsToSaveOutsideUndo
    {
        get
        {
            foreach (HeldPart part in _parts.Values) if (part.IsSetOutside && part.Now != part.InFile) return true;
            return false;
        }
    }

    /// <summary>The held parts once this body is written as it stands: the file has each as it is now.</summary>
    private Dictionary<DocxPartKey, HeldPart> PartsAsSaved() =>
        _parts.ToDictionary(part => part.Key, part => part.Value with { InFile = part.Value.Now });

    // ---- One step of several changes ----

    /// <summary>The id of the step being made (<see cref="BeginStep"/>); 0: none, each change is a step.</summary>
    private long _openStep;
    /// <summary>The redo stack before the open step (its first change cleared it).</summary>
    private Stack<Splice>? _redoBeforeStep;

    /// <summary>The changes from here to <see cref="EndStep"/> are one undo step: undone together, the last first, and redone together.</summary>
    public void BeginStep()
    {
        if (_openStep != 0) throw new InvalidOperationException("A step is being made.");
        _openStep = _nextId;
        _redoBeforeStep = _redo.Count > 0 ? _redo : null;
    }

    public void EndStep()
    {
        long step = _openStep;
        Stack<Splice>? before = _redoBeforeStep;
        (_openStep, _redoBeforeStep) = (0, null);       // (kept no longer: it holds what its steps wrote)
        if (_undo.Count == 0 || _undo.Peek().Group != step) return;     // nothing was changed
        if (_redo.Count == 0) _clearedRedo = before;
        Splice last = _undo.Pop();
        _undo.Push(_undo.Count > 0 && _undo.Peek().Group == step ? last : last with { Group = 0 });
    }

    /// <summary>Takes back what the open step changed so far; whether it had changed anything.</summary>
    public bool AbortStep()
    {
        long step = _openStep;
        bool any = false;
        for (; _undo.Count > 0 && _undo.Peek().Group == step; any = true) TakeBackLast();
        _openStep = 0;
        if (_redo.Count == 0 && _redoBeforeStep is { } before) _redo = before;
        (_clearedRedo, _redoBeforeStep) = (null, null);
        return any;
    }

    /// <summary>Takes back the last step, all its changes, for good (its journal record could not be written).</summary>
    public void TakeBackLastStep()
    {
        long step = _undo.Peek().Group;
        do TakeBackLast();
        while (step != 0 && _undo.Count > 0 && _undo.Peek().Group == step);
    }

    /// <summary>An undo (or redo) of a step failed after <paramref name="made"/> of its changes: they are taken back; when that fails too the history is dropped.</summary>
    public void TakeBackHalfStep(int made, bool undo)
    {
        try { for (; made > 0; made--) _ = undo ? Redo() : Undo(); }
        catch
        {
            _undo.Clear();
            _redo.Clear();
            throw;
        }
    }

    /// <summary>The changes of the step on top of a stack, the next one first: that one's pieces are this tree's, the others' as the stack holds them (<see cref="Next"/>).</summary>
    private Splice[] TopStep(Stack<Splice> steps)
    {
        if (Next(steps) is not { } top) return [];
        long group = top.Group;
        return group == 0 ? [top] : steps.TakeWhile(splice => splice.Group == group).ToArray();
    }

    public Splice[] NextUndoStep => TopStep(_undo);
    public Splice[] NextRedoStep => TopStep(_redo);

    /// <summary>One entry a step, by the change of it that was named.</summary>
    internal static IEnumerable<DocxEditStep> StepsOf(IEnumerable<Splice> steps)
    {
        long group = 0;
        DocxEditStep named = default;
        bool any = false;
        foreach (Splice splice in steps)
        {
            if (any && group != 0 && splice.Group == group)
            {
                if (named == default) named = splice.Step;
                continue;
            }
            if (any) yield return named;
            (any, group, named) = (true, splice.Group, splice.Step);
        }
        if (any) yield return named;
    }

    /// <summary>For tests: the parts that are not as the file has them (one only looked at is as good as not held).</summary>
    private string PartsFingerprint() =>
        string.Join(";", _parts.Where(part => part.Value.Now != part.Value.InFile).OrderBy(part => part.Key.ToString(), StringComparer.Ordinal).Select(part => $"{part.Key.PartName}/{part.Key.Element}/{part.Key.Value}={part.Value.Now}"));
}
