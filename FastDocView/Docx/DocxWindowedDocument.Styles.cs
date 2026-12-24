using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// Styles changed by edits (updated to match the selection, renamed, deleted). Each change is on its undo step with the style as it
/// was and as it became (<see cref="DocxLiveBody.StyleChange"/>); the cascade (<see cref="_styles"/>) always has the styles as they
/// stand, and the save writes the changed ones over the styles part's.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>Styles change with the edit being made: blocks far from it may look and count otherwise, so the index is built again.</summary>
    private bool _stylesChanging;

    private static bool IsCustomStyle(XElement style) => style.Attribute(DocxStyleCascade.W + "customStyle") is { } custom && DocxStyleCascade.IsOn(custom);

    private static string? Value(XElement style, string name) => (string?)style.Element(DocxStyleCascade.W + name)?.Attribute(DocxStyleCascade.W + "val");

    internal string? StyleDefinitionForTest(string styleId) => _styles.DefinitionOf(styleId);

    private void SetCascadeStyle(string id, string? xml)
    {
        if (xml is null) _styles.RemoveStyle(id);
        else _styles.AddStyle(XElement.Parse(xml));
    }

    /// <summary>Whether a change of styles can change how any block looks or is indexed: not when only a name changed (but a heading's name is its level).</summary>
    private static bool LooksChange(DocxLiveBody.StyleChange[] changes)
    {
        static string? WithoutName(string? xml)
        {
            if (xml is null) return null;
            XElement style = XElement.Parse(xml);
            if (Value(style, "name")?.StartsWith("heading", StringComparison.OrdinalIgnoreCase) != true) style.Elements(DocxStyleCascade.W + "name").Remove();
            return style.ToString(SaveOptions.DisableFormatting);
        }
        return changes.Any(change => WithoutName(change.Before) != WithoutName(change.After));
    }

    /// <summary>
    /// Whether a style that was there looks otherwise or is gone after the changes (as they were made, not as an undo takes them
    /// back): blocks the edit did not touch may change with it.
    /// </summary>
    private static bool ChangesOthers(DocxLiveBody.StyleChange[] changes) =>
        changes.Any(change => change.After is null) || LooksChange(changes.Where(change => change.Before is not null && change.After is not null).ToArray());

    /// <summary>The styles changed: what was drawn from them (notes, headers) is drawn again, the index built again when told.</summary>
    private void StylesChangedLocked(bool reindex)
    {
        NoteContentChangedLocked();
        _headerFooterHtmlCache.Clear();
        _headerFooterHtmlCacheCharacters = 0;
        if (reindex) ReindexLiveLocked();
    }

    /// <summary>
    /// <paramref name="changes"/> set, with the body change <paramref name="editBody"/> makes (false: none), as one undo step.
    /// False when nothing changed. A failure leaves the styles and the body as they were.
    /// </summary>
    private bool ChangeStylesLocked(DocxLiveBody live, int blockIndex, IEnumerable<DocxLiveBody.StyleChange> changes, Func<bool> editBody)
    {
        // a built-in style made for the edit (BuiltInStyleLocked) and changed by it is one change: new
        List<DocxLiveBody.StyleChange> all = changes.ToList();
        foreach (XElement style in _addedStyles)
        {
            string id = (string)style.Attribute(DocxStyleCascade.W + "styleId")!;
            int at = all.FindIndex(change => change.Id == id);
            if (at >= 0) all[at] = new(id, null, all[at].After);
            else all.Add(new(id, null, DocxStyleCascade.TextOf(style)));
        }
        _addedStyles.Clear();
        DocxLiveBody.StyleChange[] changed = all.Where(change => change.Before != change.After).ToArray();
        if (changed.Length == 0) return editBody();
        bool pushed = false;
        _stylesChanging = ChangesOthers(changed);
        try
        {
            foreach (DocxLiveBody.StyleChange change in changed) SetCascadeStyle(change.Id, change.After);      // known while the blocks are indexed
            if (editBody())
            {
                live.AddStylesToLast(changed);
                StylesChangedLocked(reindex: false);
            }
            else
            {
                live.PushStyles(changed, blockIndex);
                pushed = true;
                StylesChangedLocked(LooksChange(changed));
            }
            return true;
        }
        catch
        {
            if (pushed) live.TakeBackLast();
            foreach (DocxLiveBody.StyleChange change in changed) SetCascadeStyle(change.Id, change.Before);
            try { ReindexLiveLocked(); }
            catch (Exception again) when (again is not OutOfMemoryException) { }    // the file is gone or changed: the host reopens it
            throw;
        }
        finally { _stylesChanging = false; }
    }

    private DocxEditOutcome UpdateStyleLocked(DocxLiveBody live, int blockIndex, DocxParagraphUpdateStyle update)
    {
        update.Format?.Validate();
        (string? found, XElement? added) = ResolveParagraphStyleLocked(update.StyleName, update.StyleDefinition);
        string id = found ?? _styles.DefaultParagraphStyleId ?? throw new DocxEditRefusedException("The document has no default paragraph style to update.", DocxEditRefusal.Style);
        string? before = _styles.DefinitionOf(id);
        XElement style = added ?? XElement.Parse(before!);

        (string xml, int offset, bool atCaret, IReadOnlyList<XElement> ofTable) = FirstTextLocked(blockIndex, update.EndBlock, update.Offset, update.EndOffset);
        string look = DocxStyleFromText.Definition(xml, offset, atCaret, update.StyleName, id, _styles.DefaultParagraphStyleId, held => _styles.StyleTypeOf(held) == "paragraph", update.Format);
        XElement direct = InTableLocked(look, ofTable);
        List<(string Id, XElement Style)> paragraphChain = _styles.ChainOf(Value(direct, "basedOn"));
        // what it is based on stays when the paragraph's style has it under it too; else its properties would show through the new look
        bool Fits(string? on) => on is null || _styles.ChainOf(on).All(below => below.Id != id && paragraphChain.Any(layer => layer.Id == below.Id));
        string? basedOn = Value(style, "basedOn");
        if (!Fits(basedOn)) basedOn = Fits(_styles.DefaultParagraphStyleId) ? _styles.DefaultParagraphStyleId : null;
        var under = new HashSet<string>(_styles.ChainOf(basedOn).Select(layer => layer.Id), StringComparer.Ordinal);
        // its list and outline level stay its own, those it had from a base it no longer has too (a list's id and level each on its own)
        XNamespace w = DocxStyleCascade.W;
        List<XElement> sources = basedOn == Value(style, "basedOn") ? [style] : _styles.ChainOf(id).Select(layer => layer.Style).Append(style).ToList();
        XElement? Held(params string[] path) => sources.Select(layer => path.Aggregate(layer.Element(w + "pPr"), (at, name) => at?.Element(w + name))).LastOrDefault(found => found is not null);
        var own = new List<XElement>();
        if (new[] { Held("numPr", "ilvl"), Held("numPr", "numId") }.Where(part => part is not null).ToList() is { Count: > 0 } list) own.Add(new XElement(w + "numPr", list));
        if (Held("outlineLvl") is { } outline) own.Add(outline);
        XElement made = DocxStyleUpdate.Updated(style, own, paragraphChain.Where(layer => !under.Contains(layer.Id)).ToList(), direct, basedOn);

        var changes = new List<DocxLiveBody.StyleChange> { new(id, before, DocxStyleCascade.TextOf(made)) };
        // a linked style's character half has the same run properties (w:link)
        if (Value(style, "link") is { } link && _styles.StyleTypeOf(link) == "character" && _styles.DefinitionOf(link) is { } half)
        {
            XElement character = XElement.Parse(half);
            character.Elements(DocxStyleCascade.W + "rPr").Remove();
            if (made.Element(DocxStyleCascade.W + "rPr") is { } run) character.Add(new XElement(run));
            changes.Add(new(link, half, DocxStyleCascade.TextOf(character)));
        }
        string? styleId = id == _styles.DefaultParagraphStyleId ? null : id;
        // the paragraph's own outline level is not the style's: it stays on it
        string given = Regex.Replace(look, "<[^<>]*outlineLvl[^<>]*/>", "", RegexOptions.CultureInvariant);
        int tables = 0;
        string Put(string paragraph, bool inTable) => DocxParagraphFormatter.SetStyle(DocxStyleFromText.WithoutWhatTheStyleGives(paragraph, given, inTable), styleId);
        bool changed = ChangeStylesLocked(live, blockIndex, changes, () =>
            ReplaceParagraphsLocked(live, blockIndex, update.EndBlock, (_, paragraph) => Put(paragraph, false), countTable: () => tables++,
                editTable: (block, table) => DocxTableEditor.EditParagraphs(table, block == blockIndex ? update.Offset : 0, block == update.EndBlock ? update.EndOffset : int.MaxValue,
                    (paragraph, _, _, _) => Put(paragraph, true))));
        return new DocxEditOutcome(changed, SkippedTables: tables);
    }

    private DocxEditOutcome RenameStyleLocked(DocxLiveBody live, int blockIndex, DocxRenameStyle rename)
    {
        (string before, XElement style) = CustomStyleLocked(rename.StyleId);
        ThrowUnlessFreeStyleName(rename.NewName, rename.StyleId);
        XNamespace w = DocxStyleCascade.W;
        if (style.Element(w + "name") is { } name) name.SetAttributeValue(w + "val", rename.NewName);
        else style.AddFirst(new XElement(w + "name", new XAttribute(w + "val", rename.NewName)));
        return new DocxEditOutcome(ChangeStylesLocked(live, blockIndex, [new(rename.StyleId, before, DocxStyleCascade.TextOf(style))], () => false));
    }

    private DocxEditOutcome DeleteStyleLocked(DocxLiveBody live, int blockIndex, DocxDeleteStyle delete)
    {
        string id = delete.StyleId;
        (string before, XElement style) = CustomStyleLocked(id);
        if (id == _styles.DefaultParagraphStyleId) throw new DocxEditRefusedException("The default paragraph style is not deleted.", DocxEditRefusal.Style);
        XNamespace w = DocxStyleCascade.W;
        var changes = new List<DocxLiveBody.StyleChange> { new(id, before, null) };
        foreach ((string otherId, XElement other) in _styles.AllStyles())
        {
            if (otherId == id || (Value(other, "basedOn") != id && Value(other, "next") != id && Value(other, "link") != id)) continue;
            var made = new XElement(other);
            if (Value(made, "basedOn") == id) made = DocxStyleUpdate.WithBase(made, style, Value(style, "basedOn"));
            if (Value(made, "next") == id) made.Elements(w + "next").Remove();
            if (Value(made, "link") == id) made.Elements(w + "link").Remove();
            changes.Add(new(otherId, _styles.DefinitionOf(otherId), DocxStyleCascade.TextOf(made)));
        }
        // the blocks naming it: one pass over the body's bytes, a block at a time; only those from the first to the last are written
        byte[] named = Encoding.UTF8.GetBytes(DocxEditXmlText.EscapeAttribute(id));
        int first = -1, last = -1;
        DocxPieceTree tree = live.Tree;
        for (int block = 0; block < tree.BlockCount; block++)
        {
            long start = tree.BlockStartOffset(block);
            byte[] bytes = live.Read(start, tree.BlockEndOffset(block) - start);
            if (bytes.AsSpan().IndexOf("pStyle"u8) < 0 || bytes.AsSpan().IndexOf(named) < 0 || !(IsParagraphBlock(bytes) || IsTableBlock(bytes))) continue;
            if (first < 0) first = block;
            last = block;
        }
        string Plain(string paragraph) =>
            DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(paragraph, "pStyle"), DocxParagraphPropertyXml.PrefixOf(paragraph) + "val") is { } held
            && DocxEditXmlText.Unescape(held) == id ? DocxParagraphFormatter.SetStyle(paragraph, null) : paragraph;
        // a table the editor does not model keeps the name: a paragraph naming no style is drawn as the default style's
        string PlainTable(string table)
        {
            try { return DocxTableEditor.EditParagraphs(table, 0, int.MaxValue, (paragraph, _, _, _) => Plain(paragraph)); }
            catch (DocxEditRefusedException) { return table; }
        }
        return new DocxEditOutcome(ChangeStylesLocked(live, first < 0 ? blockIndex : first, changes, () =>
            first >= 0 && ReplaceParagraphsLocked(live, first, last, (_, paragraph) => Plain(paragraph), countTable: () => { }, editTable: (_, table) => PlainTable(table))));
    }

    private (string Before, XElement Style) CustomStyleLocked(string id)
    {
        string before = _styles.DefinitionOf(id) ?? throw new DocxEditRefusedException($"The document has no style \"{id}\".", DocxEditRefusal.Style);
        XElement style = XElement.Parse(before);
        if (!IsCustomStyle(style)) throw new DocxEditRefusedException($"\"{id}\" is one of Word's own styles.", DocxEditRefusal.Style);
        return (before, style);
    }

    private void ThrowUnlessFreeStyleName(string name, string? exceptId = null)
    {
        bool isTaken = string.Equals(name, "Normal", StringComparison.OrdinalIgnoreCase)
                       || _styles.AllStyles().Any(style => style.Id != exceptId && string.Equals(Value(style.Style, "name"), name, StringComparison.OrdinalIgnoreCase));
        if (isTaken || !DocxStyleFromText.IsName(name))
            throw new DocxEditRefusedException(isTaken ? $"A style is named \"{name}\" already." : $"\"{name}\" is not a style name.", DocxEditRefusal.StyleName);
    }

    /// <summary>The range's first paragraph with text (none: its first), where the range starts in it, and whether the range is a caret.</summary>
    private (string Xml, int Offset, bool AtCaret, IReadOnlyList<XElement> OfTable) FirstTextLocked(int blockIndex, int endBlock, int offset, int endOffset)
    {
        bool atCaret = endBlock == blockIndex && endOffset == offset;
        (string Xml, int From, DocxTableText? Table, int Index)? first = null;
        foreach ((string Xml, int From, DocxTableText? Table, int Index) paragraph in ParagraphsFromLocked(blockIndex, endBlock, offset, endOffset))
        {
            first ??= paragraph;
            if (atCaret) break;
            if (DocxParagraphEditor.Text(paragraph.Xml).Length > paragraph.From) { first = paragraph; break; }
        }
        return first is { } found ? (found.Xml, found.From, atCaret, found.Table is { } table ? TableStyleLayersLocked(table, table.Paragraphs[found.Index].Cell) : [])
            : throw new DocxEditRefusedException("There is no paragraph to take the look of.");
    }

    /// <summary>What the cell's table style gives its text: each style of its chain, then the parts for the cell in their order (DocxStyleCascade.TableStyleTextLayers).</summary>
    private List<XElement> TableStyleLayersLocked(DocxTableText text, DocxTableText.Cell cell)
    {
        var conditions = new DocxTableCellConditions(text, cell.Row.Table, _styles);
        if (conditions.StyleId is null) return [];
        List<XElement> chain = _styles.ChainOf(conditions.StyleId).Select(layer => layer.Style).ToList();
        DocxTableConditions here = conditions.Of(cell);
        var layers = new List<XElement>(chain);
        foreach ((DocxTableConditions condition, string type) in DocxTableConditionOrder.Layers)
            if ((here & condition) != 0) layers.AddRange(chain.SelectMany(style => style.Elements(DocxStyleCascade.W + "tblStylePr")).Where(part => (string?)part.Attribute(DocxStyleCascade.W + "type") == type));
        return layers;
    }

    /// <summary>The look of a character style; null when the document has none of the id.</summary>
    private XElement? CharacterLookLocked(string styleId) =>
        _styles.StyleTypeOf(styleId) == "character" ? DocxStyleUpdate.RunLookOf(_styles.ChainOf(styleId).Select(layer => layer.Style)) : null;

    /// <summary>A style made from a paragraph, with what its table's style gives it (<see cref="DocxStyleUpdate.WithTable"/>).</summary>
    private XElement InTableLocked(string definition, IReadOnlyList<XElement> ofTable)
    {
        XElement style = XElement.Parse(definition);
        return DocxStyleUpdate.WithTable(style, ofTable, _styles.ChainOf(Value(style, "basedOn")).Select(layer => layer.Style).ToList());
    }

    /// <summary>The ids of the styles the save writes itself, deleted ones too (what still names one is drawn as the default style's): an overwrite of a changed file need not find them there.</summary>
    private List<string> StyleIdsOfTheSaveLocked() =>
        _live is not { } live ? [] : live.StylesToSave().Select(style => style.Id).Concat(live.Styles.Where(style => style.Value is null).Select(style => style.Key)).ToList();

    /// <summary>
    /// The styles of <paramref name="changed"/> that the part has, replaced in its text or taken out (one defined twice: the last is
    /// the one that counts, the others go); false when each is as it should be already. They are found by their tags, in the order
    /// the parse has them (comments passed over).
    /// </summary>
    private static bool ReplaceStyles(ref string text, XElement root, IReadOnlyDictionary<string, string?> changed)
    {
        XNamespace w = DocxStyleCascade.W;
        List<XElement> styles = root.Elements(w + "style").ToList();
        static XElement Bare(XElement style)
        {
            var bare = new XElement(style);
            bare.DescendantsAndSelf().Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();
            return bare;
        }
        string? prefix = root.GetPrefixOfNamespace(w);
        string name = Regex.Escape(string.IsNullOrEmpty(prefix) ? "style" : prefix + ":style");
        var close = new Regex("</" + name + "\\s*>", RegexOptions.CultureInvariant);
        var places = new List<(int Start, int End)>();
        foreach (Match tag in Regex.Matches(text, "<!--.*?-->|(?<open><" + name + "(?=[\\s/>])(?:[^>\"']|\"[^\"]*\"|'[^']*')*>)", RegexOptions.Singleline | RegexOptions.CultureInvariant))
        {
            if (!tag.Groups["open"].Success) continue;
            int end = tag.Index + tag.Length;
            if (!tag.Value.EndsWith("/>", StringComparison.Ordinal)) end = close.Match(text, end) is { Success: true } closed ? closed.Index + closed.Length : -1;
            places.Add((tag.Index, end));
        }
        if (places.Count != styles.Count || places.Any(place => place.End < 0)) throw new InvalidDataException("The styles part's styles were not found.");
        var last = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int i = 0; i < styles.Count; i++)
            if ((string?)styles[i].Attribute(w + "styleId") is { } id) last[id] = i;
        var result = new StringBuilder(text.Length);
        int copied = 0;
        bool replaced = false;
        for (int i = 0; i < styles.Count; i++)
        {
            string? id = (string?)styles[i].Attribute(w + "styleId");
            if (id is null || !changed.TryGetValue(id, out string? now)) continue;
            bool counts = last[id] == i;
            if (counts && now is not null && XNode.DeepEquals(Bare(styles[i]), Bare(XElement.Parse(now)))) continue;
            result.Append(text, copied, places[i].Start - copied);
            if (counts) result.Append(now);
            copied = places[i].End;
            replaced = true;
        }
        if (replaced) text = result.Append(text, copied, text.Length - copied).ToString();
        return replaced;
    }
}
