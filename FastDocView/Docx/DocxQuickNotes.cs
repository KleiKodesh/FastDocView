using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Html;
using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// The quick search's notes (<see cref="WordDocumentQuickSearch"/>): the note references and the sections' note numbering
/// read from the body blocks' bytes by the index scanner's own rules (<see cref="DocxBodyBlockScanner"/>: every opening
/// <c>w:footnoteReference</c> / <c>w:endnoteReference</c> tag inside a block, w:customMarkFollows = no number; a w:sectPr
/// that is a body child or a pPr child outside tables, its w:footnotePr / w:endnotePr numFmt / numStart / numRestart), then
/// each note rendered as <see cref="DocxWindowedDocument"/> renders it for the notes search.
/// </summary>
internal sealed class DocxQuickNoteScan
{
    public List<DocxNoteReference> References { get; } = new();
    public List<int> SectionLastBlocks { get; } = new();
    public List<WordDocumentNoteNumberRule> SectionFootnoteRules { get; } = new();
    public List<WordDocumentNoteNumberRule> SectionEndnoteRules { get; } = new();

    /// <summary>Set when a block holds markup this read does not tokenize the index scanner's way (comment / CDATA / PI / DOCTYPE).</summary>
    public string? Undecidable { get; private set; }

    /// <summary>Some block's bytes hold "noteReference".</summary>
    public bool SawNoteBytes { get; private set; }

    /// <summary>Some block holds note references and field markup: only the index scanner's references are exact there.</summary>
    public bool HasNotesNearFields { get; private set; }

    /// <summary>The references the index scanner recorded over the same part (its own rules, fields followed).</summary>
    public void UseReferences(IReadOnlyList<DocxNoteReference> references)
    {
        References.Clear();
        References.AddRange(references);
        HasNotesNearFields = false;
    }

    private readonly int[] _autoNumbers = new int[2];
    private readonly WordDocumentNoteNumberRule[] _rules = new WordDocumentNoteNumberRule[2];
    private int _sectionDepth = -1, _sectionNoteKind = -1;

    /// <summary>One whole body block (from its start tag to the next block's start).</summary>
    public void Block(int blockIndex, ReadOnlySpan<byte> bytes)
    {
        bool hasNotes = bytes.IndexOf("noteReference"u8) >= 0;
        SawNoteBytes |= hasNotes;
        bool hasSection = bytes.IndexOf("w:sectPr"u8) >= 0;
        if (!hasNotes && !hasSection) return;
        if (bytes.IndexOf("<!"u8) >= 0 || bytes.IndexOf("<?"u8) >= 0) { Undecidable ??= "comment, CDATA or PI in a block with notes or sections"; return; }
        // a note in a field's saved result Word replaces is not numbered or listed (DocxBodyBlockScanner.IsInReplacedResult):
        // that needs the fields, which this read does not follow - the index scanner's references answer (WordDocumentQuickSearch)
        if (hasNotes && (bytes.IndexOf(":Fallback"u8) >= 0 || bytes.IndexOf("w:fldChar"u8) >= 0 || bytes.IndexOf("w:fldSimple"u8) >= 0)) HasNotesNearFields = true;
        int depth = 0, openTables = 0, openParagraphProperties = -1;
        int position = 0;
        while (true)
        {
            int open = bytes.Slice(position).IndexOf((byte)'<');
            if (open < 0) return;
            position += open;
            int end = TagEnd(bytes, position);
            if (end < 0) { Undecidable ??= "unfinished tag in a block"; return; }
            ReadOnlySpan<byte> tag = bytes.Slice(position + 1, end - position - 1);
            position = end + 1;
            bool isClosing = tag.Length > 0 && tag[0] == (byte)'/';
            int nameStart = isClosing ? 1 : 0;
            int nameEnd = nameStart;
            while (nameEnd < tag.Length && tag[nameEnd] != (byte)'>' && tag[nameEnd] != (byte)'/' && tag[nameEnd] > (byte)' ') nameEnd++;
            ReadOnlySpan<byte> name = tag.Slice(nameStart, nameEnd - nameStart);
            bool isSelfClosing = !isClosing && tag.Length > 0 && tag[tag.Length - 1] == (byte)'/';
            if (isClosing)
            {
                depth--;
                if (name.SequenceEqual("w:sectPr"u8) && _sectionDepth >= 0 && depth == _sectionDepth) SectionClosed(blockIndex);
                if (name.SequenceEqual("w:pPr"u8) && depth == openParagraphProperties) openParagraphProperties = -1;
                if (name.SequenceEqual("w:tbl"u8) && openTables > 0) openTables--;
                continue;
            }
            string attributesText = "";
            bool isWordName = name.Length > 2 && name[0] == (byte)'w' && name[1] == (byte)':';
            if (isWordName && depth > 0) attributesText = Encoding.ASCII.GetString(tag.Slice(nameEnd).ToArray());
            if (depth > 0)
            {
                if (name.SequenceEqual("w:footnoteReference"u8) || name.SequenceEqual("w:endnoteReference"u8))
                    NoteReference(blockIndex, name[2] == (byte)'f' ? WordDocumentNoteKind.Footnote : WordDocumentNoteKind.Endnote, attributesText);
                else if (_sectionDepth >= 0 && depth == _sectionDepth + 1 && (name.SequenceEqual("w:footnotePr"u8) || name.SequenceEqual("w:endnotePr"u8)))
                    _sectionNoteKind = name[2] == (byte)'f' ? 0 : 1;
                else if (_sectionDepth >= 0 && depth == _sectionDepth + 2 && _sectionNoteKind >= 0)
                {
                    if (name.SequenceEqual("w:numFmt"u8)) SectionNoteProperty(0, attributesText);
                    else if (name.SequenceEqual("w:numStart"u8)) SectionNoteProperty(1, attributesText);
                    else if (name.SequenceEqual("w:numRestart"u8)) SectionNoteProperty(2, attributesText);
                }
            }
            if (!isSelfClosing)
            {
                if (name.SequenceEqual("w:pPr"u8)) openParagraphProperties = depth;
                else if (name.SequenceEqual("w:tbl"u8)) openTables++;
            }
            if (name.SequenceEqual("w:sectPr"u8) && _sectionDepth < 0
                && (depth == 0 || (openTables == 0 && openParagraphProperties >= 0 && depth == openParagraphProperties + 1)))
            {
                _sectionDepth = depth;
                _sectionNoteKind = -1;
                _rules[0] = WordDocumentNoteNumberRule.FootnoteDefault;
                _rules[1] = WordDocumentNoteNumberRule.EndnoteDefault;
                if (isSelfClosing) SectionClosed(blockIndex);
            }
            if (!isSelfClosing) depth++;
        }
    }

    private void NoteReference(int blockIndex, WordDocumentNoteKind kind, string attributes)
    {
        if (!int.TryParse(AttributeValue(attributes, "w:id="), out int id)) return;
        string? customMark = AttributeValue(attributes, "w:customMarkFollows=");
        bool isCustomMark = customMark is "1" or "true" or "on";
        int number = isCustomMark ? 0 : ++_autoNumbers[(int)kind];
        References.Add(new DocxNoteReference(blockIndex, kind, id, number));
    }

    private void SectionNoteProperty(int which, string attributes)
    {
        if (AttributeValue(attributes, "w:val=") is not { } value) return;
        WordDocumentNoteNumberRule rule = _rules[_sectionNoteKind];
        if (which == 0) rule = rule with { Format = value };
        else if (which == 1) { if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int start) && start >= 0) rule = rule with { Start = start }; }
        else rule = rule with { Restart = value switch { "eachSect" => WordDocumentNoteRestart.EachSection, "eachPage" => WordDocumentNoteRestart.EachPage, _ => WordDocumentNoteRestart.Continuous } };
        _rules[_sectionNoteKind] = rule;
    }

    private void SectionClosed(int lastBlock)
    {
        bool isBodyLevel = _sectionDepth == 0;
        _sectionDepth = -1;
        if (SectionLastBlocks.Count > 0 && SectionLastBlocks[SectionLastBlocks.Count - 1] >= lastBlock)
        {
            if (!isBodyLevel) { SectionFootnoteRules[SectionFootnoteRules.Count - 1] = _rules[0]; SectionEndnoteRules[SectionEndnoteRules.Count - 1] = _rules[1]; }
            return;
        }
        SectionLastBlocks.Add(lastBlock);
        SectionFootnoteRules.Add(_rules[0]);
        SectionEndnoteRules.Add(_rules[1]);
    }

    private static string? AttributeValue(string attributes, string attributeWithEquals)
    {
        int valueStart = attributes.IndexOf(attributeWithEquals, StringComparison.Ordinal);
        if (valueStart < 0) return null;
        valueStart += attributeWithEquals.Length + 1;
        int valueEnd = attributes.IndexOfAny(['"', '\''], valueStart);
        return valueEnd < 0 ? null : attributes.Substring(valueStart, valueEnd - valueStart);
    }

    private static int TagEnd(ReadOnlySpan<byte> xml, int start)
    {
        int cursor = start + 1;
        while (true)
        {
            int found = xml.Slice(cursor).IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (found < 0) return -1;
            cursor += found;
            if (xml[cursor] == (byte)'>') return cursor;
            int closeQuote = xml.Slice(cursor + 1).IndexOf(xml[cursor]);
            if (closeQuote < 0) return -1;
            cursor += 1 + closeQuote + 1;
        }
    }
}

/// <summary>Renders the notes of a quick read the way <see cref="DocxWindowedDocument.RenderNotes"/> does over a complete index.</summary>
internal sealed class DocxQuickNoteRenderer : IDisposable
{
    private readonly DocxDocumentParts _parts;
    private readonly DocxQuickNoteScan _scan;
    private readonly DocxNoteXmlReader _noteReader;
    private readonly DocxBlockHtmlRenderer _renderer;
    private readonly Dictionary<(WordDocumentNoteKind kind, int id), DocxNoteReference> _noteNumbers = new();
    private readonly WordDocumentNoteNumbering _numbering;
    private readonly Dictionary<string, XDocument?> _relatedPartCache = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Dictionary<string, (string Type, string PartName)>> _relationshipsCache = new(StringComparer.Ordinal);

    public DocxQuickNoteRenderer(Stream package, DocxDocumentParts parts, DocxQuickNoteScan scan, Fields.WordFieldContext fieldContext)
    {
        _parts = parts;
        _scan = scan;
        foreach (DocxNoteReference reference in scan.References) _noteNumbers[(reference.Kind, reference.NoteId)] = reference;
        var firstBlocks = new List<int>(scan.SectionLastBlocks.Count);
        for (int i = 0; i < scan.SectionLastBlocks.Count; i++) firstBlocks.Add(i == 0 ? 0 : scan.SectionLastBlocks[i - 1] + 1);
        _numbering = new WordDocumentNoteNumbering(firstBlocks, scan.SectionFootnoteRules, scan.SectionEndnoteRules);
        ZipEntryLocation? footnotes = DocxRandomAccessIndexBuilder.LocateTextEntry(package, parts.PartNames.Footnotes);
        ZipEntryLocation? endnotes = DocxRandomAccessIndexBuilder.LocateTextEntry(package, parts.PartNames.Endnotes);
        _noteReader = DocxNoteXmlReader.OverIncrementalParts(package,
            footnotes is null ? null : new DocxIncrementalNotesPart(package, footnotes, DocxRandomAccessIndexBuilder.DefaultCheckpointSpanBytes),
            endnotes is null ? null : new DocxIncrementalNotesPart(package, endnotes, DocxRandomAccessIndexBuilder.DefaultCheckpointSpanBytes));
        fieldContext.IsRightToLeftText = parts.Styles.IsDocumentRightToLeft;
        _renderer = new DocxBlockHtmlRenderer(parts.Styles, ResolveNoteLabel, parts.HyperlinkTargets, parts.FootnoteHyperlinkTargets, parts.EndnoteHyperlinkTargets, PictureId)
        {
            RelatedPart = ReadRelatedPart, PictureSize = ReadPictureSize, PartPictureId = PartPictureId, FieldContext = fieldContext,
        };
    }

    /// <summary>Note <paramref name="index"/>: its label and its HTML as the notes search reads it (theme-aware markup).</summary>
    public (string label, string html) Render(int index)
    {
        DocxNoteReference reference = _scan.References[index];
        string label = Label(reference);
        XElement? body = _noteReader.Read(reference.Kind, reference.NoteId);
        string html = body is null ? "" : _renderer.RenderNote(body, reference.Kind, label);
        return (label, Html.WordHtmlColor.ThemeAwareMarkup(html));
    }

    private string Label(DocxNoteReference reference) => _numbering.Label(reference.Kind, reference.Number, reference.BlockIndex, NotesBefore);

    private (int number, string label)? ResolveNoteLabel(WordDocumentNoteKind kind, int noteId)
        => _noteNumbers.TryGetValue((kind, noteId), out DocxNoteReference reference) ? (reference.Number, Label(reference)) : null;

    private int NotesBefore(WordDocumentNoteKind kind, int blockIndex)
    {
        List<DocxNoteReference> references = _scan.References;
        int low = 0, high = references.Count;
        while (low < high) { int middle = (low + high) >> 1; if (references[middle].BlockIndex < blockIndex) low = middle + 1; else high = middle; }
        for (int i = low - 1; i >= 0; i--)
            if (references[i].Kind == kind && references[i].Number > 0) return references[i].Number;
        return 0;
    }

    private IReadOnlyDictionary<string, string> PicturePartsOf(WordDocumentNoteKind? part) => part switch
    {
        null => _parts.ImageParts,
        WordDocumentNoteKind.Footnote => _parts.FootnoteImageParts,
        _ => _parts.EndnoteImageParts,
    };

    private string? PictureId(WordDocumentNoteKind? part, string relationshipId)
        => PicturePartsOf(part).TryGetValue(relationshipId, out string? partName) && WordPictureHtml.ContentTypeOf(partName) is not null
            ? (part switch { null => "m", WordDocumentNoteKind.Footnote => "f", _ => "e" }) + ":" + relationshipId
            : null;

    private IReadOnlyDictionary<string, (string Type, string PartName)> RelatedPartsOf(WordDocumentNoteKind? part) => part switch
    {
        null => _parts.RelatedParts,
        WordDocumentNoteKind.Footnote => _parts.FootnoteRelatedParts,
        _ => _parts.EndnoteRelatedParts,
    };

    private (string Type, string PartName, XDocument Xml)? ReadRelatedPart(WordDocumentNoteKind? part, string relationshipId)
    {
        if (!RelatedPartsOf(part).TryGetValue(relationshipId, out var related)) return null;
        if (!_relatedPartCache.TryGetValue(related.PartName, out XDocument? xml))
        {
            if (_relatedPartCache.Count >= 16) _relatedPartCache.Clear();
            _relatedPartCache[related.PartName] = xml = _parts.ReadPartXml(related.PartName);
        }
        return xml is null ? null : (related.Type, related.PartName, xml);
    }

    private Dictionary<string, (string Type, string PartName)> RelationshipsOf(string partName)
    {
        if (_relationshipsCache.TryGetValue(partName, out var relationships)) return relationships;
        if (_relationshipsCache.Count >= 16) _relationshipsCache.Clear();
        return _relationshipsCache[partName] = _parts.ReadRelationshipsOf(partName);
    }

    private string? PartPictureId(string partName, string relationshipId)
        => RelationshipsOf(partName).TryGetValue(relationshipId, out var target) && target.Type.EndsWith("/image", StringComparison.OrdinalIgnoreCase)
           && WordPictureHtml.ContentTypeOf(target.PartName) is not null ? "x:" + partName + "#" + relationshipId : null;

    private (double WidthPt, double HeightPt)? ReadPictureSize(WordDocumentNoteKind? part, string relationshipId)
        => PicturePartsOf(part).TryGetValue(relationshipId, out string? partName) ? WordPictureSize.Read(_parts.ReadPartBytes(partName)) : null;

    public void Dispose() => _noteReader.Dispose();
}
