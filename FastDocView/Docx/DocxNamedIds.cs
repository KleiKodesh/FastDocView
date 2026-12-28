using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// The lists (w:numId) and paragraph styles (w:pStyle) a document names without having them. Such a paragraph is no list item and has the
/// default look, and its id is kept (LibreOffice gives it no list either: DomainMapper.cxx, LN_CT_NumPr_numId): a list or style an edit makes
/// must not take the id, or the paragraph would become its item, or take its look (Word: scripts/word-dangling-ids-probe.ps1). Those of the
/// body, its text boxes and the notes are in the index; those of headers, footers and comments are read before the first id is made. Only grows:
/// an id an edit took out can come back with an undo.
/// </summary>
internal sealed class DocxNamedIds
{
    public HashSet<int> Lists { get; } = [];
    public HashSet<string> Styles { get; } = new(StringComparer.Ordinal);
    public bool IsEmpty => Lists.Count == 0 && Styles.Count == 0;

    public DocxNamedIds() { }

    public DocxNamedIds(IEnumerable<int> lists, IEnumerable<string> styles)
    {
        Lists.UnionWith(lists);
        Styles.UnionWith(styles);
    }

    public void Add(DocxNamedIds others)
    {
        Lists.UnionWith(others.Lists);
        Styles.UnionWith(others.Styles);
    }

    public DocxNamedIds Copy() => new(Lists, Styles);

    /// <summary>Those the document has no definition of.</summary>
    public DocxNamedIds Without(DocxStyleCascade styles, DocxNumberingDefinitions numbering) =>
        new(Lists.Where(id => !numbering.Has(id)), Styles.Where(id => styles.StyleTypeOf(id) is null));
}
