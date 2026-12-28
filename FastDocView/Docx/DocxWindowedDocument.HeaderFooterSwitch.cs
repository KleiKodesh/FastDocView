using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// Headers and footers put on and taken out, different first page, different odd and even pages (<see cref="DocxHeaderFooterSwitching"/> decides): the
/// sections' w:sectPr, the parts made, copied and taken out, and w:evenAndOddHeaders in one undo step. Work: every section's w:sectPr read once, those
/// changed written; the index follows from the changed section to the first one that shows what it showed.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    private const string EvenAndOddSetting = "evenAndOddHeaders";

    private bool HasEvenAndOddLocked() =>
        _live is { } live && live.Parts.TryGetValue(new DocxPartKey(SettingsPartName, EvenAndOddSetting), out DocxLiveBody.HeldPart? held)
            ? held.Now is { } xml && (DocxPartElements.Tag.Of(xml).Attribute("val") is not { } value || DocxOnOff.IsOn(value))
            : _parts.Compatibility.HasEvenAndOddHeaders;

    /// <summary>The header or footer part a relationship of the document names, one made by an edit too.</summary>
    private string? HeaderFooterPartOfLocked(string relationshipId) => _live?.PartOfRelationship(relationshipId) ?? _parts.HeaderFooterPartOf(relationshipId);

    /// <summary>What the header and footer commands show of the section of <paramref name="blockIndex"/>: read from its own w:sectPr and the setting.</summary>
    public DocxHeaderFooterState HeaderFooterState(int blockIndex)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (blockIndex < 0 || blockIndex >= _blocks.BlockCount) throw new ArgumentOutOfRangeException(nameof(blockIndex));
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.");
                int[] ends = _index.SectionLastBlocks;
                if (ends.Length == 0) return new DocxHeaderFooterState(0, false, HasEvenAndOddLocked(), default, new bool[DocxSectionReferences.Slots]);
                int section = Array.FindIndex(ends, end => end >= blockIndex);
                if (section < 0) section = ends.Length - 1;
                (string?[] references, bool hasTitlePage) = DocxSectionReferenceXml.Read(CurrentBlockXmlLocked(ends[section])) ?? (new string?[DocxSectionReferences.Slots], false);
                return new DocxHeaderFooterState(section, hasTitlePage, HasEvenAndOddLocked(), _index.SectionLayouts[section].Headers, Array.ConvertAll(references, id => id is null));
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private DocxEditOutcome SwitchHeaderFooterLocked(DocxLiveBody live, int blockIndex, Func<DocxSectionReferenceState, int, DocxHeaderFooterSwitching> decide)
    {
        if (blockIndex < 0 || blockIndex >= _blocks.BlockCount) throw new ArgumentOutOfRangeException(nameof(blockIndex));
        int[] ends = _index!.SectionLastBlocks;
        WordDocumentSection[] layouts = _index.SectionLayouts;
        // a body without section properties (one section, all defaults): they go after its last block, as Word puts them
        bool addsProperties = ends.Length == 0;
        if (addsProperties) { ends = [_blocks.BlockCount - 1]; layouts = [default]; }
        var blocks = new string[ends.Length];
        var sections = new DocxSectionReferenceSet[ends.Length];
        for (int i = 0; i < ends.Length; i++)
        {
            blocks[i] = CurrentBlockXmlLocked(ends[i]);
            if (addsProperties) blocks[i] += $"<{DocxEditXmlTags.Read(blocks[i])[0].Prefix}sectPr/>";
            (string?[] references, bool hasTitlePage) = DocxSectionReferenceXml.Read(blocks[i]) ?? throw new DocxEditRefusedException($"Block {ends[i]} ends a section but holds no section properties.");
            sections[i] = new DocxSectionReferenceSet(layouts[i].Start, hasTitlePage, references);
        }
        var before = new DocxSectionReferenceState(sections, HasEvenAndOddLocked());
        int section = Array.FindIndex(ends, end => end >= blockIndex);
        DocxHeaderFooterSwitching plan = decide(before, section < 0 ? ends.Length - 1 : section);

        var step = new DocxStepParts();
        var made = new Dictionary<string, string>(StringComparer.Ordinal);
        DocxSectionReferenceState after = plan.After;
        foreach (DocxHeaderFooterSwitching.NewPart part in plan.NewParts)
        {
            string name = part.IsFooter ? "footer" : "header";
            (string text, string? relationships) = part.CopyOf is { } id ? CopyOfHeaderFooterLocked(id, name, step) : (EmptyHeaderFooter(name), null);
            (string partName, string relationshipId) = AddPartLocked(step, name + "{n}.xml", DocxSectionReferenceXml.RelationshipNamespace + "/" + name,
                $"application/vnd.openxmlformats-officedocument.wordprocessingml.{name}+xml", text);
            if (relationships is not null) step.SetText(DocxPackagePartNames.RelationshipsPartName(partName), relationships);
            made[part.Id] = relationshipId;
        }
        foreach (DocxSectionReferenceSet one in after.Sections)
            for (int slot = 0; slot < one.References.Length; slot++) if (one.References[slot] is { } id && made.TryGetValue(id, out string? relationshipId)) one.References[slot] = relationshipId;

        string? prefix = DocxSectionReferenceXml.RelationshipPrefix(_index.RootOpenTag);
        var splices = new List<(int First, int Last, string Xml)>();
        for (int i = 0; i < ends.Length; i++)
            if (after.Sections[i].HasTitlePage != sections[i].HasTitlePage || !after.Sections[i].References.SequenceEqual(sections[i].References))
                splices.Add((ends[i], ends[i], DocxSectionReferenceXml.With(blocks[i], after.Sections[i].References, after.Sections[i].HasTitlePage, prefix)));
        // a part no section names any more is out of the document (LibreOffice deletes the header's text); an undo brings it back
        var kept = new HashSet<string>(after.Sections.SelectMany(one => one.References).OfType<string>().Select(HeaderFooterPartOfLocked).OfType<string>(), StringComparer.OrdinalIgnoreCase);
        foreach (string partName in sections.SelectMany(one => one.References).OfType<string>().Select(HeaderFooterPartOfLocked).OfType<string>().Distinct(StringComparer.OrdinalIgnoreCase))
            if (!kept.Contains(partName) && HasPartNowLocked(live, partName)) step.Remove(partName);
        if (after.HasEvenAndOdd != before.HasEvenAndOdd) step.SetSetting(EvenAndOddSetting, after.HasEvenAndOdd ? $"<w:{EvenAndOddSetting} xmlns:w=\"{DocxNoteEditor.WordNamespace}\"/>" : null);

        if (!StepLocked(live, blockIndex, splices, step)) return new DocxEditOutcome(false);
        return new DocxEditOutcome(true) { ChangedBlocks = splices.OrderBy(splice => splice.First).SelectMany(splice => new[] { splice.First, splice.Last }).ToArray(),
            Parts = [.. step.Requests.Select(request => request.Key.PartName).Concat(step.Settings.Select(_ => SettingsPartName)).Distinct(StringComparer.Ordinal)] };
    }

    /// <summary>Whether the part a reference names holds nothing to see: one paragraph at most, without text or anything else in it.</summary>
    private bool IsHeaderFooterEmptyLocked(string relationshipId) =>
        HeaderFooterPartOfLocked(relationshipId) is not { } partName || HeaderFooterBytesNowLocked(partName) is not { } bytes
        || StoryRoot(bytes) is not { } root || !root.Elements().Skip(1).Any() && !root.Descendants(DocxHtml.DocxStyleCascade.W + "r").Any();

    /// <summary>One empty paragraph, in Word's Header / Footer style, made when the document has none (LibreOffice: RES_POOLCOLL_HEADER, DocumentLayoutManager.cxx MakeLayoutFormat).</summary>
    private string EmptyHeaderFooter(string name)
    {
        string root = name == "footer" ? "ftr" : "hdr";
        string style = BuiltInStyleLocked(name) is { } id ? $"<w:pPr><w:pStyle w:val=\"{DocxEditXmlText.EscapeAttribute(id)}\"/></w:pPr>" : "";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<w:{root} xmlns:w=\"{DocxNoteEditor.WordNamespace}\"><w:p>{style}</w:p></w:{root}>";
    }

    private static readonly Regex BookmarkStart = new(@"<(?<p>[\w.-]+:)?bookmarkStart\b[^>]*>", RegexOptions.CultureInvariant);
    private static readonly Regex NameAttribute = new(@"(?<before>\s(?:[\w.-]+:)?name\s*=\s*[""'])(?<name>[^""']*)", RegexOptions.CultureInvariant);
    private static readonly Regex ParagraphIds = new(@"\s[\w.-]+:(?:paraId|textId|anchorId|editId)\s*=\s*(?:""[^""]*""|'[^']*')", RegexOptions.CultureInvariant);
    private static readonly Regex DrawingId = new(@"(?<before><(?:[\w.-]+:)?docPr\b[^>]*?\sid\s*=\s*[""'])(?<id>\d+)", RegexOptions.CultureInvariant);
    private static readonly Regex ShapeId = new(@"(?<before>_x0000_[si])(?<id>\d+)(?=[""'])", RegexOptions.CultureInvariant);
    private static readonly Regex Tags = new(@"<[^!?][^>]*>", RegexOptions.CultureInvariant);
    private static readonly Regex ControlId = new(@"<(?<p>[\w.-]+:)?id\b[^>]*/>", RegexOptions.CultureInvariant);
    private static readonly Regex ControlProperties = new(@"<(?<p>[\w.-]+:)?sdtPr\b[^>]*(?<!/)>.*?</\k<p>sdtPr>", RegexOptions.CultureInvariant | RegexOptions.Singleline);

    /// <summary>
    /// A header's text for a part of its own, with its relationships (pictures, links): LibreOffice docdesc.cxx CopyMasterHeader (GetNodes().Copy_,
    /// CopyFlyInFlyImpl, CopyBookmarks). Bookmarks get the first free numbered name (DocumentContentOperationsManager.cxx CopyBookmarks, docbm.cxx
    /// getUniqueMarkName); ids that name one paragraph or content control are left out. Tracked changes stay as marked (Word's data).
    /// </summary>
    private (string Text, string? Relationships) CopyOfHeaderFooterLocked(string relationshipId, string name, DocxStepParts step)
    {
        if (HeaderFooterPartOfLocked(relationshipId) is not { } partName || PartTextLocked(partName) is not { } text) return (EmptyHeaderFooter(name), null);
        text = Tags.Replace(text, tag => ParagraphIds.Replace(tag.Value, ""));
        text = ControlProperties.Replace(text, properties => ControlId.Replace(properties.Value, ""));
        string[]? stories = null;
        // the other headers and footers, as they stand and as this step makes them: read once a command, never for a key
        string[] Stories() => stories ??= _index!.HeaderFooterParts.Select(PartTextLocked).Concat(step.Requests.Select(request => request.Text)).OfType<string>().ToArray();
        text = WithOwnDrawingIds(text, Stories);
        HashSet<string>? taken = null;
        text = BookmarkStart.Replace(text, start => NameAttribute.Replace(start.Value, attribute =>
        {
            if (taken is null)
            {
                taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (string part in Stories())
                    foreach (Match other in BookmarkStart.Matches(part)) taken.Add(System.Net.WebUtility.HtmlDecode(NameAttribute.Match(other.Value).Groups["name"].Value));
            }
            string was = System.Net.WebUtility.HtmlDecode(attribute.Groups["name"].Value), free;
            int number = 1;
            do
            {
                string end = "_Copy_" + number++.ToString(CultureInfo.InvariantCulture);
                free = (was.Length + end.Length > 40 ? was.Substring(0, 40 - end.Length) : was) + end;
            }
            while (taken.Contains(free) || _index!.BlockOfBookmark(free) is not null);
            taken.Add(free);
            return attribute.Groups["before"].Value + DocxEditXmlText.EscapeAttribute(free);
        }));
        return (text, PartTextLocked(DocxPackagePartNames.RelationshipsPartName(partName)));
    }

    /// <summary>
    /// The copy's drawings with ids of their own, as LibreOffice's export gives every drawing one (docxattributeoutput.cxx CreateDocPrAttrList: GetUniqueId;
    /// vmlexport.cxx GenerateShapeId): wp:docPr by a number made from the text (as Word's own are large and scattered; the body is not read for them), a VML
    /// shape the next free one of its block of 1024 (o:idmap), what names it with it.
    /// </summary>
    private static string WithOwnDrawingIds(string text, Func<string[]> stories)
    {
        if (DrawingId.IsMatch(text))
        {
            var taken = new HashSet<long>(stories().SelectMany(part => DrawingId.Matches(part).Cast<Match>()).Select(match => long.Parse(match.Groups["id"].Value, CultureInfo.InvariantCulture)));
            uint hash = 2166136261;
            foreach (char c in text) hash = (hash ^ c) * 16777619;
            long next = 0x10000000 + hash % 0x60000000;
            text = DrawingId.Replace(text, match =>
            {
                while (!taken.Add(next)) next++;
                return match.Groups["before"].Value + next.ToString(CultureInfo.InvariantCulture);
            });
        }
        if (!ShapeId.IsMatch(text)) return text;
        var shapes = new HashSet<long>(stories().SelectMany(part => ShapeId.Matches(part).Cast<Match>()).Select(match => long.Parse(match.Groups["id"].Value, CultureInfo.InvariantCulture)));
        var own = new Dictionary<long, long>();
        return ShapeId.Replace(text, match =>
        {
            long id = long.Parse(match.Groups["id"].Value, CultureInfo.InvariantCulture);
            if (!own.TryGetValue(id, out long now))
            {
                now = id / 1024 * 1024 + 1;
                while (!shapes.Add(now)) now++;
                own[id] = now;
            }
            return match.Groups["before"].Value + now.ToString(CultureInfo.InvariantCulture);
        });
    }

    // ---- The index ----

    /// <summary>For tests: every section's layout, those alike not merged.</summary>
    internal WordDocumentSection[] SectionLayoutsForTest() { lock (_readLock) return (WordDocumentSection[])_index!.SectionLayouts.Clone(); }

    /// <summary>The sections (by their place among them) whose w:sectPr the step under way changed; null: no step over several places is.</summary>
    private SortedSet<int>? _storiesToFollow;

    /// <summary>
    /// The <paramref name="changed"/> sections show other headers, or may: each one's stories read from its own references and the section before it, then
    /// the sections after it, up to the first that shows what it showed (what follows hangs on it alone). Each section is read once.
    /// </summary>
    private void FollowStoriesLocked(SortedSet<int> changed)
    {
        if (changed.Count == 0) return;
        int[] ends = _index!.SectionLastBlocks;
        WordDocumentSection[] layouts = (WordDocumentSection[])_index.SectionLayouts.Clone();
        bool isChanged = false;
        int next = 0;
        foreach (int from in changed)
            for (int i = Math.Max(from, next); i < ends.Length; i++)
            {
                next = i + 1;
                if (DocxSectionReferenceXml.Read(CurrentBlockXmlLocked(ends[i])) is not { } own) break;
                WordDocumentHeaderFooterSet before = i > 0 ? layouts[i - 1].Headers : default;
                int Story(int slot, int inherited) => own.References[slot] is { } id ? StoryIdOfLocked(id) : inherited;
                var stories = new WordDocumentHeaderFooterSet(Story(0, before.HeaderDefault), Story(1, before.HeaderFirst), Story(2, before.HeaderEven),
                                                              Story(3, before.FooterDefault), Story(4, before.FooterFirst), Story(5, before.FooterEven));
                if (stories == layouts[i].Headers) break;
                layouts[i] = layouts[i] with { Headers = stories };
                _index.SetSectionLayout(ends[i], layouts[i]);
                isChanged = true;
            }
        if (isChanged) _sections = null;
    }

    private int StoryIdOfLocked(string relationshipId)
    {
        if (HeaderFooterPartOfLocked(relationshipId) is not { } partName) return 0;
        string[] parts = _index!.HeaderFooterParts;
        int at = Array.IndexOf(parts, partName);
        if (at >= 0) return at + 1;
        _index.WithHeaderFooterParts([.. parts, partName]);
        return parts.Length + 1;
    }
}
