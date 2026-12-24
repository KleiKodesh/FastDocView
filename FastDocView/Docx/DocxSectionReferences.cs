namespace FastDocView.Docx;

/// <summary>
/// What a section's w:sectPr itself says of headers and footers, for commands that change what one section shows and nothing in the others.
/// </summary>
/// <param name="Start">How the section starts as laid out (<see cref="WordDocumentSection.Start"/>: LibreOffice's rules for nextColumn and a turned page applied).</param>
/// <param name="HasTitlePage">w:titlePg.</param>
/// <param name="References">The relationship id of each slot's reference (<see cref="DocxSectionReferences.HeaderDefault"/> ...); null: the section has none.</param>
internal sealed record DocxSectionReferenceSet(WordDocumentSectionStart Start, bool HasTitlePage, string?[] References)
{
    public bool HasOwn => References.Any(id => id is not null);
}

/// <summary>A document's sections with their references, and w:evenAndOddHeaders.</summary>
internal sealed record DocxSectionReferenceState(IReadOnlyList<DocxSectionReferenceSet> Sections, bool HasEvenAndOdd);

/// <summary>
/// Which references a command adds so that the sections after the one it changes show what they showed. In Word's file a section without a
/// reference of a kind takes the one before it ([MS-OI29500] 2.1.294 b); in LibreOffice each page style holds its own copy, and
/// SwWrtShell::ChangeHeaderOrFooter (wrtsh1.cxx) changes the style named alone. So the first later section that would show something else gets a reference
/// to the part it showed. Only computed here; the caller writes.
/// </summary>
internal static class DocxSectionReferences
{
    public const int HeaderDefault = 0, HeaderFirst = 1, HeaderEven = 2, FooterDefault = 3, FooterFirst = 4, FooterEven = 5, Slots = 6;

    private static int DefaultOf(int slot) => slot / 3 * 3;

    /// <summary>
    /// Whether a section shares the page style of the one before it, so a command on that one changes this one too: LibreOffice
    /// PropertyMap.cxx SectionPropertyMap::InheritOrFinalizePageStyles, called from CloseSectionGroup for a continuous section and for a nextColumn one that
    /// stays so. A header or footer reference of its own, of any kind, gives it a style (DomainMapper_Impl.cxx PushPageHeaderFooter); w:titlePg does not.
    /// </summary>
    public static bool GoesAlong(DocxSectionReferenceSet section, DocxSectionReferenceSet? before) =>
        before is not null && !section.HasOwn && section.Start is WordDocumentSectionStart.Continuous or WordDocumentSectionStart.NextColumn;

    /// <summary>The reference of <paramref name="slot"/> that <paramref name="section"/> has or takes from the sections before it; null: none.</summary>
    public static string? Taken(DocxSectionReferenceState state, int section, int slot)
    {
        for (int i = section; i >= 0; i--) if (state.Sections[i].References[slot] is { } id) return id;
        return null;
    }

    /// <summary>Whether pages of the slot's kind are told apart: the first page by the section's w:titlePg, even ones by the document's setting.</summary>
    public static bool Shows(DocxSectionReferenceState state, int section, int slot) =>
        (slot % 3) switch { 1 => state.Sections[section].HasTitlePage, 2 => state.HasEvenAndOdd, _ => true };

    /// <summary>What the section's pages of the slot's kind show: while the kind is off, the default.</summary>
    public static string? Shown(DocxSectionReferenceState state, int section, int slot) => Taken(state, section, Shows(state, section, slot) ? slot : DefaultOf(slot));

    /// <summary>
    /// The references to add after a command: in <paramref name="after"/> (as the command leaves it) section <paramref name="fromAfter"/> is the first one the
    /// command was not made on, and it is section <paramref name="fromBefore"/> of <paramref name="before"/>; so is each one after it. For each kind, up to the first
    /// section with a reference of its own: a section that would now show another part gets a reference to the one it showed (Id null: it showed none, and
    /// needs an empty part). Sections that share the changed one's page style go with it; one that does not tell the kind apart is left.
    /// </summary>
    public static List<(int Section, int Slot, string? Id)> KeepShown(DocxSectionReferenceState before, int fromBefore, DocxSectionReferenceState after, int fromAfter)
    {
        int first = fromAfter;
        for (int at = fromBefore; first < after.Sections.Count && at > 0 && GoesAlong(before.Sections[at], before.Sections[at - 1]); at++) first++;
        var added = new List<(int, int, string?)>();
        for (int slot = 0; slot < Slots; slot++)
        {
            string? now = first > 0 ? Taken(after, first - 1, slot) : null;
            for (int section = first; section < after.Sections.Count && after.Sections[section].References[slot] is null; section++)
            {
                if (!Shows(after, section, slot)) continue;
                string? shown = Shown(before, section - fromAfter + fromBefore, slot);
                if (shown == now) continue;
                added.Add((section, slot, shown));
                now = shown;
            }
        }
        return added;
    }
}
