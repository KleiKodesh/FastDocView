namespace FastDocView.Docx;

/// <summary>What <see cref="DocxSwitchHeaderFooter"/> switches.</summary>
public enum DocxHeaderFooterSwitch : byte { Header, Footer, DifferentFirstPage, DifferentOddAndEven }

/// <summary>
/// A header or footer put on or taken out, or a different first page / different odd and even pages switched, in the section of the block it is
/// applied at (<paramref name="IsWholeDocument"/>: in every section; different odd and even pages always is, w:evenAndOddHeaders being the document's).
/// One undo step. What the sections not named show stays as it is.
/// </summary>
public sealed record DocxSwitchHeaderFooter(DocxHeaderFooterSwitch What, bool IsOn, bool IsWholeDocument = false) : DocxParagraphEdit;

/// <summary>The pages a header or footer part is for.</summary>
public enum DocxHeaderFooterKind : byte { Default, First, Even }

/// <summary>
/// Word's "Link to Previous" of one header or footer of the section of the block it is applied at. Off: a part of its own, a copy of what it shows; on: its own
/// reference goes and it shows the section before's. One undo step; the sections after keep what they show. The first section has none before it.
/// </summary>
public sealed record DocxLinkHeaderFooter(DocxHeaderFooterKind Kind, bool IsFooter, bool IsLinked) : DocxParagraphEdit;

/// <summary>
/// The headers and footers of one section, for the commands' buttons. <paramref name="Shown"/>: the part of each kind, its own or taken from before (0: none).
/// <paramref name="IsLinked"/>: default, first, even header, then the footers: no reference of its own (Word's Link to Previous; no choice in section 0).
/// </summary>
public sealed record DocxHeaderFooterState(int Section, bool HasDifferentFirstPage, bool HasDifferentOddAndEven, WordDocumentHeaderFooterSet Shown, bool[] IsLinked);

/// <summary>
/// What a switch does to the sections' references, by LibreOffice's rules; computed only. A section here is LibreOffice's page style: with the
/// sections after it that share it (<see cref="DocxSectionReferences.GoesAlong"/>). Every section is judged as it was before the command.
/// <list type="bullet">
/// <item>On: wrtsh1.cxx SwWrtShell::ChangeHeaderOrFooter, docdesc.cxx SwDoc::CopyMasterHeader (an own first / left format not there yet is made, empty).
/// A header there already is kept, where LibreOffice puts an empty one over it.</item>
/// <item>Off: the same; CopyMasterHeader with !rHead.IsActive() takes the first and left ones too.</item>
/// <item>Different first page, different odd and even: docdesc.cxx SwDoc::ChgPageDesc brings back the stashed one, else CopyMasterHeader copies the default.
/// Off leaves the part where it is: Word's data keeps it, LibreOffice stashes it.</item>
/// </list>
/// </summary>
internal sealed class DocxHeaderFooterSwitching
{
    /// <summary>A part to make: <see cref="Id"/> stands for its relationship until it has one.</summary>
    /// <param name="CopyOf">The reference whose part is copied; null: an empty one.</param>
    internal sealed record NewPart(string Id, bool IsFooter, string? CopyOf);

    private readonly DocxSectionReferenceState _before;
    private readonly DocxSectionReferenceSet[] _after;
    private bool _hasEvenAndOdd;

    public List<NewPart> NewParts { get; } = [];
    public DocxSectionReferenceState After => new(_after, _hasEvenAndOdd);

    private DocxHeaderFooterSwitching(DocxSectionReferenceState before)
    {
        _before = before;
        _after = before.Sections.Select(section => section with { References = (string?[])section.References.Clone() }).ToArray();
        _hasEvenAndOdd = before.HasEvenAndOdd;
    }

    /// <param name="section">The section named; it stands for the whole style it shares. Not looked at for the whole document.</param>
    /// <param name="isEmpty">Whether the part of a reference holds nothing: a header taken out where one would be inherited is an empty part.</param>
    public static DocxHeaderFooterSwitching Of(DocxSectionReferenceState before, DocxSwitchHeaderFooter command, int section, Func<string, bool> isEmpty)
    {
        var plan = new DocxHeaderFooterSwitching(before);
        bool isEverywhere = command.IsWholeDocument || command.What == DocxHeaderFooterSwitch.DifferentOddAndEven;
        while (!isEverywhere && section > 0 && plan.GoesAlong(section)) section--;
        for (int one = isEverywhere ? 0 : section; one < (isEverywhere ? before.Sections.Count : section + 1); one++)
        {
            if (one > 0 && plan.GoesAlong(one)) continue;
            switch (command.What)
            {
                case DocxHeaderFooterSwitch.Header or DocxHeaderFooterSwitch.Footer:
                    int kind = command.What == DocxHeaderFooterSwitch.Footer ? DocxSectionReferences.FooterDefault : DocxSectionReferences.HeaderDefault;
                    if (command.IsOn) plan.PutOn(one, kind);
                    else plan.TakeOut(one, kind, isEmpty);
                    break;
                case DocxHeaderFooterSwitch.DifferentFirstPage: plan.SetFirstPage(one, command.IsOn, isEverywhere); break;
                default: if (command.IsOn && !before.HasEvenAndOdd) plan.CopyDefaults(one, DocxSectionReferences.HeaderEven, isInheritedFollowed: true); break;
            }
        }
        if (command.What == DocxHeaderFooterSwitch.DifferentOddAndEven) plan._hasEvenAndOdd = command.IsOn;
        if (!isEverywhere) plan.KeepAfter(section);
        return plan;
    }

    /// <summary>
    /// Word's data alone (LibreOffice has no link; its import copies the header, PropertyMap.cxx CopyLastHeaderFooter): the section named itself, though it
    /// share the page style of the one before.
    /// </summary>
    public static DocxHeaderFooterSwitching Of(DocxSectionReferenceState before, DocxLinkHeaderFooter command, int section)
    {
        var plan = new DocxHeaderFooterSwitching(before);
        int slot = (command.IsFooter ? DocxSectionReferences.FooterDefault : DocxSectionReferences.HeaderDefault) + (int)command.Kind;
        if (section == 0 || before.Sections[section].References[slot] is null == command.IsLinked) return plan;
        plan._after[section].References[slot] = command.IsLinked ? null : plan.New(slot, DocxSectionReferences.Taken(before, section, slot));
        plan.KeepAfter(section);
        return plan;
    }

    /// <summary>The sections after <paramref name="section"/> that would show something else get a reference to what they showed.</summary>
    private void KeepAfter(int section)
    {
        foreach ((int later, int slot, string? id) in DocxSectionReferences.KeepShown(_before, section + 1, After, section + 1))
            _after[later].References[slot] = id ?? New(slot, null);
    }

    private bool GoesAlong(int section) => DocxSectionReferences.GoesAlong(_before.Sections[section], _before.Sections[section - 1]);

    private string New(int slot, string? copyOf)
    {
        var part = new NewPart("new:" + NewParts.Count.ToString(System.Globalization.CultureInfo.InvariantCulture), slot >= DocxSectionReferences.FooterDefault, copyOf);
        NewParts.Add(part);
        return part.Id;
    }

    private void PutOn(int section, int kind)
    {
        bool hasDefault = DocxSectionReferences.Taken(_before, section, kind) is not null;
        if (!hasDefault) _after[section].References[kind] = New(kind, null);
        for (int slot = kind + 1; slot < kind + 3; slot++)
        {
            bool isEven = slot == kind + 2;
            // an even one alone missing: LibreOffice has it as an empty one already (PropertyMap.cxx setHeaderFooterProperties: not shared, no text)
            if (isEven && hasDefault || !DocxSectionReferences.Shows(_before, section, slot)) continue;
            if (DocxSectionReferences.Taken(_before, section, slot) is null) _after[section].References[slot] = New(slot, null);
        }
    }

    private void TakeOut(int section, int kind, Func<string, bool> isEmpty)
    {
        string?[] own = _before.Sections[section].References;
        if (Enumerable.Range(kind, 3).All(slot => DocxSectionReferences.Taken(_before, section, slot) is not { } id || own[slot] is not null && isEmpty(id))) return;
        for (int slot = kind; slot < kind + 3; slot++)
            _after[section].References[slot] = section > 0 && DocxSectionReferences.Taken(After, section - 1, slot) is not null ? New(slot, null) : null;
    }

    private void SetFirstPage(int section, bool isOn, bool isEverywhere)
    {
        if (isOn && !_before.Sections[section].HasTitlePage)
        {
            _after[section] = _after[section] with { HasTitlePage = true };
            CopyDefaults(section, DocxSectionReferences.HeaderFirst, isEverywhere);
        }
        if (isOn) return;
        // the sections that share the style: one that keeps its own w:titlePg would go on showing a first page
        for (int one = section; one < _after.Length && (one == section || GoesAlong(one)); one++) _after[one] = _after[one] with { HasTitlePage = false };
    }

    /// <summary>
    /// The one place that says what a first or even header is when it is switched on: a copy of the default, as LibreOffice has it (Word: an empty one, which
    /// would be <see cref="New"/> without the id). The kind's part, for header and footer: one there, its own or taken from before, is used as it is; else a copy of the default.
    /// </summary>
    /// <param name="isInheritedFollowed">The sections before are switched too: a section whose default is theirs follows them.</param>
    private void CopyDefaults(int section, int slot, bool isInheritedFollowed)
    {
        foreach (int of in new[] { slot, slot + 3 })
        {
            int main = of / 3 * 3;
            if (DocxSectionReferences.Taken(_before, section, of) is not null || DocxSectionReferences.Taken(_before, section, main) is not { } id) continue;
            bool follows = isInheritedFollowed && _before.Sections[section].References[main] is null && DocxSectionReferences.Taken(After, section, of) is not null;
            if (!follows) _after[section].References[of] = New(of, id);
        }
    }
}
