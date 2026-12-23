using System.Text;
using System.Xml.Linq;

namespace FastDocView.DocxHtml;

/// <summary>
/// word/numbering.xml (ECMA-376 §17.9): numId → abstractNumId → per-level number format, start value, label pattern
/// ("%1.", "%1.%2"), restart rule, legal numbering, suffix and label run properties. The level a paragraph uses is looked
/// up the way Open-Xml-PowerTools' ListItemRetriever does it (num/lvlOverride/lvl first — "applied in place of" the
/// abstract level, §17.9.9 — then the abstractNum's lvl); an abstractNum with w:numStyleLink takes its levels from the
/// abstractNum of the num that the linked numbering style's numPr names (§17.9.21). Lists sharing an abstractNum continue
/// one sequence unless a num carries a startOverride. Labels are computed once at index time by
/// <see cref="DocxListCounter"/>, because a windowed renderer never sees the earlier items.
/// </summary>
public sealed class DocxNumberingDefinitions
{
    private static readonly XNamespace W = DocxStyleCascade.W;

    /// <param name="Restart">w:lvlRestart (§17.9.10): null = restart after any higher level; 0 = never; N = when a level 1..N (one-based) is used.</param>
    /// <param name="IsLegal">w:isLgl (§17.9.4): every level shown in this level's text is decimal.</param>
    /// <param name="Suffix">w:suff (§17.9.28): tab (the default), space or nothing after the label.</param>
    /// <param name="RunProperties">The level's w:rPr: the label's own formatting.</param>
    public sealed record LevelDefinition(string Format, string Text, int Start, int? Restart = null, bool IsLegal = false,
                                         string Suffix = "tab", XElement? RunProperties = null,
                                         XElement? ParagraphProperties = null, string Justification = "left", int? PictureBulletId = null,
                                         Html.WordListLabelLegacy? Legacy = null);

    /// <summary>
    /// A w:numPicBullet (17.9.20): the picture's relationship id in numbering.xml's part (VML v:imagedata r:id or a DrawingML
    /// a:blip r:embed) and its stored size, points. Word scales the bullet to the label's font and keeps only this ratio.
    /// </summary>
    public readonly record struct PictureBullet(string RelationshipId, double WidthPt, double HeightPt);

    private Dictionary<int, PictureBullet>? _pictureBullets;
    private readonly byte[]? _partBytes;
    private readonly XElement? _partRoot;

    private readonly Dictionary<int, int> _abstractIdByNumId = new();
    private readonly Dictionary<int, Dictionary<int, int>> _startOverridesByNumId = new();
    private readonly Dictionary<(int numId, int level), LevelDefinition> _overrideLevels = new();
    private readonly Dictionary<(int abstractId, int level), LevelDefinition> _levels = new();
    private readonly Dictionary<int, string> _numStyleLinkByAbstractId = new();
    private readonly Func<string, int>? _numIdOfStyle;

    // Lazy source (numbering.xml cut into its top-level elements): a num / abstractNum is parsed on first use. Null when
    // every definition is in the tables — the part was given parsed, or could not be cut and was parsed whole.
    private readonly DocxNumberingPartSlices? _slices;
    private readonly HashSet<int> _loadedNums = new();
    private readonly HashSet<int> _loadedAbstractNums = new();

    /// <param name="numIdOfStyle">A numbering style's numId (its pPr/numPr), for w:numStyleLink; -1 when it has none.</param>
    public DocxNumberingDefinitions(XDocument? numberingDocument, Func<string, int>? numIdOfStyle = null)
    {
        _numIdOfStyle = numIdOfStyle;
        _partRoot = numberingDocument?.Root;
        ReadWhole(numberingDocument);
    }

    /// <summary>
    /// From the part's bytes: only the lists a window uses are parsed (<see cref="DocxNumberingPartSlices"/>), so a big
    /// document's first window does not pay for a megabyte of numbering it never shows. A malformed
    /// definition keeps what precedes its own error and the others are read as they are: a definition, once handed out, never goes away
    /// (a scan keeps a list's number and asks for its label later) and does not depend on which list was asked for first. A part the
    /// slicer cannot follow is parsed whole; when that fails too, only what precedes the first error is there.
    /// </summary>
    public DocxNumberingDefinitions(byte[]? numberingPart, Func<string, int>? numIdOfStyle = null)
    {
        _numIdOfStyle = numIdOfStyle;
        if (numberingPart is null) return;
        _partBytes = numberingPart;
        _slices = DocxNumberingPartSlices.TryCut(numberingPart);
        if (_slices is null) ReadWholeBytes(numberingPart);
    }

    private void ReadWholeBytes(byte[] numberingPart)
        => ReadWhole(WordDocumentXml.LoadPartKeepingContentBeforeFirstError(() => new MemoryStream(numberingPart, writable: false)));

    private void ReadWhole(XDocument? numberingDocument)
    {
        XElement? root = numberingDocument?.Root;
        if (root is null) return;
        foreach (XElement num in root.Elements(W + "num")) ReadNum(num);
        foreach (XElement abstractNum in root.Elements(W + "abstractNum")) ReadAbstractNum(abstractNum);
    }

    private void ReadNum(XElement num)
    {
        int? numId = DocxStyleCascade.TwipsAttribute(num, "numId");
        int? abstractId = DocxStyleCascade.TwipsAttribute(num.Element(W + "abstractNumId"), "val");
        if (numId is not { } id || abstractId is not { } abstractNumId) return;
        _abstractIdByNumId[id] = abstractNumId;
        foreach (XElement levelOverride in num.Elements(W + "lvlOverride"))
        {
            int level = DocxStyleCascade.TwipsAttribute(levelOverride, "ilvl") ?? 0;
            if (DocxStyleCascade.TwipsAttribute(levelOverride.Element(W + "startOverride"), "val") is { } start)
            {
                if (!_startOverridesByNumId.TryGetValue(id, out var overrides)) _startOverridesByNumId[id] = overrides = new Dictionary<int, int>();
                overrides[level] = start;
            }
            if (levelOverride.Element(W + "lvl") is { } lvl) _overrideLevels[(id, level)] = ReadLevel(lvl);
        }
    }

    private void ReadAbstractNum(XElement abstractNum)
    {
        int? abstractId = DocxStyleCascade.TwipsAttribute(abstractNum, "abstractNumId");
        if (abstractId is not { } id) return;
        if ((string?)abstractNum.Element(W + "numStyleLink")?.Attribute(W + "val") is { } link) _numStyleLinkByAbstractId[id] = link;
        foreach (XElement level in abstractNum.Elements(W + "lvl"))
        {
            int levelIndex = DocxStyleCascade.TwipsAttribute(level, "ilvl") ?? 0;
            _levels[(id, levelIndex)] = ReadLevel(level);
        }
    }

    /// <summary>Parses the w:num elements with this id (lazy source only; every one, in order, as the whole-part parse layers duplicates).</summary>
    private void EnsureNum(int numId)
    {
        if (_slices is null || !_loadedNums.Add(numId) || !_slices.NumsById.TryGetValue(numId, out List<DocxNumberingPartSlices.Slice>? slices)) return;
        foreach (DocxNumberingPartSlices.Slice slice in slices) ReadNum(_slices.Parse(slice));
    }

    private void EnsureAbstractNum(int abstractId)
    {
        if (_slices is null || !_loadedAbstractNums.Add(abstractId) || !_slices.AbstractNumsById.TryGetValue(abstractId, out List<DocxNumberingPartSlices.Slice>? slices)) return;
        foreach (DocxNumberingPartSlices.Slice slice in slices) ReadAbstractNum(_slices.Parse(slice));
    }

    private static LevelDefinition ReadLevel(XElement level)
    {
        // A custom number format is written as mc:AlternateContent (Choice Requires="w14": numFmt val="custom" w:format="...",
        // Fallback: a plain numFmt). Word's own custom formats (Greek, Turkish, Bulgarian, 001...: WordListNumberScripts) are
        // drawn as Word draws them; any other w:format takes the fallback (LibreOffice: ConversionHelper.cxx:643 reads only 001..00001).
        XElement? alternateContent = level.Elements().FirstOrDefault(e => e.Name.LocalName == "AlternateContent");
        XElement? customNumFmt = alternateContent?.Elements().Where(e => e.Name.LocalName == "Choice").Elements(W + "numFmt")
            .FirstOrDefault(e => (string?)e.Attribute(W + "val") == "custom");
        string? customFormat = customNumFmt?.Attribute(W + "format") is { } customText ? Html.WordListNumberScripts.CustomPrefix + customText.Value : null;
        XElement? numFmt = level.Element(W + "numFmt")
            ?? alternateContent?.Elements().Where(e => e.Name.LocalName == "Fallback").Elements(W + "numFmt").FirstOrDefault();
        string format = customFormat is not null && Array.IndexOf(Html.WordListNumberScripts.CustomFormatsByCode, customFormat) >= 0
            ? customFormat
            : (string?)numFmt?.Attribute(W + "val") ?? "decimal";
        // no w:lvlText, one without w:val, an empty one: no label, for a bullet as for a number (Word 16 ListString and its text export,
        // scripts/word-list-label-limits-probe.ps1; LibreOffice NumberingManager.cxx:213-226 for a bullet: no character)
        string text = (string?)level.Element(W + "lvlText")?.Attribute(W + "val") ?? "";
        int start = DocxStyleCascade.TwipsAttribute(level.Element(W + "start"), "val") ?? 1;
        int? restart = DocxStyleCascade.TwipsAttribute(level.Element(W + "lvlRestart"), "val");
        bool isLegal = level.Element(W + "isLgl") is { } legal && DocxStyleCascade.IsOn(legal.Attribute(W + "val"));
        string suffix = (string?)level.Element(W + "suff")?.Attribute(W + "val") ?? "tab";
        // w:lvlJc (17.9.7): where the label sits against its position; w:pPr (17.9.23): the level's indents and tab stops
        string justification = (string?)level.Element(W + "lvlJc")?.Attribute(W + "val") ?? "left";
        int? pictureBulletId = DocxStyleCascade.TwipsAttribute(level.Element(W + "lvlPicBulletId"), "val");
        // w:legacy (17.9.10): a Word 6 / 95 level - legacySpace / legacyIndent in twips (absent = 0) replace the suffix (WordListLabelLegacy)
        Html.WordListLabelLegacy? legacy = level.Element(W + "legacy") is { } legacyElement && DocxStyleCascade.IsOn(legacyElement.Attribute(W + "legacy"))
            ? new Html.WordListLabelLegacy(DocxStyleCascade.TwipsAttribute(legacyElement, "legacySpace") ?? 0, DocxStyleCascade.TwipsAttribute(legacyElement, "legacyIndent") ?? 0)
            : null;
        return new LevelDefinition(format, text, start, restart, isLegal, suffix, level.Element(W + "rPr"), level.Element(W + "pPr"), justification, pictureBulletId, legacy);
    }

    /// <summary>
    /// The w:numPicBullet with this id, read on first use: the part's leading numPicBullet elements only (the schema puts them
    /// first, CT_Numbering 17.9.17), with a forward-only reader that stops at the first other element. LibreOffice reads the
    /// same picture (NumberingManager.cxx:864-881 numPicBullet / pict, :884-933 lvlPicBulletId: only the aspect ratio kept).
    /// </summary>
    public PictureBullet? PictureBulletOf(int id)
    {
        Dictionary<int, PictureBullet>? bullets = _pictureBullets;
        if (bullets is null)
        {
            // filled locally and published whole: labeller passes may share these definitions
            bullets = new Dictionary<int, PictureBullet>();
            if (_partRoot is not null)
                foreach (XElement bullet in _partRoot.Elements(W + "numPicBullet")) ReadPictureBullet(bullet, bullets);
            else if (_partBytes is not null)
                try { ReadLeadingPictureBullets(_partBytes, bullets); }
                catch (System.Xml.XmlException) { }   // a malformed part: the bullets read before the error stay
            _pictureBullets = bullets;
        }
        return bullets.TryGetValue(id, out PictureBullet bulletFound) ? bulletFound : null;
    }

    private static void ReadLeadingPictureBullets(byte[] part, Dictionary<int, PictureBullet> bullets)
    {
        using var reader = System.Xml.XmlReader.Create(new MemoryStream(part, writable: false),
            new System.Xml.XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, DtdProcessing = System.Xml.DtdProcessing.Ignore });
        if (!reader.ReadToFollowing("numbering", W.NamespaceName) || reader.IsEmptyElement) return;
        reader.Read();
        while (!reader.EOF && reader.NodeType != System.Xml.XmlNodeType.EndElement)
        {
            if (reader.NodeType != System.Xml.XmlNodeType.Element) { reader.Read(); continue; }
            if (reader.LocalName != "numPicBullet" || reader.NamespaceURI != W.NamespaceName) return;
            ReadPictureBullet((XElement)XNode.ReadFrom(reader), bullets);
        }
    }

    private static readonly XNamespace RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static void ReadPictureBullet(XElement bullet, Dictionary<int, PictureBullet> bullets)
    {
        if (DocxStyleCascade.TwipsAttribute(bullet, "numPicBulletId") is not { } id) return;
        // VML (what Word writes): v:shape style width / height + v:imagedata r:id; DrawingML (w:drawing): wp:extent cx / cy + a:blip r:embed
        string? relationshipId = null;
        double width = 0, height = 0;
        foreach (XElement element in bullet.Descendants())
        {
            switch (element.Name.LocalName)
            {
                case "imagedata": relationshipId ??= (string?)element.Attribute(RelationshipsNamespace + "id"); break;
                case "blip": relationshipId ??= (string?)element.Attribute(RelationshipsNamespace + "embed"); break;
                case "shape" when (string?)element.Attribute("style") is { } style:
                    foreach (string declaration in style.Split(';'))
                    {
                        int colon = declaration.IndexOf(':');
                        if (colon < 0) continue;
                        string name = declaration.Substring(0, colon).Trim();
                        if (name == "width") width = DocxBlockHtmlRenderer.VmlLengthPoints(declaration.Substring(colon + 1).Trim());
                        else if (name == "height") height = DocxBlockHtmlRenderer.VmlLengthPoints(declaration.Substring(colon + 1).Trim());
                    }
                    break;
                case "extent" when width <= 0:
                    if (long.TryParse((string?)element.Attribute("cx"), out long cx) && long.TryParse((string?)element.Attribute("cy"), out long cy))
                        (width, height) = (cx / 12700.0, cy / 12700.0);
                    break;
            }
        }
        if (relationshipId is not null) bullets[id] = new PictureBullet(relationshipId, width, height);
    }

    /// <summary>No list at all (with the lazy source: no w:num with an id — a num without an abstractNumId then resolves to no list, as before).</summary>
    public bool IsEmpty => _abstractIdByNumId.Count == 0 && (_slices is not { } slices || slices.NumsById.Count == 0);

    /// <summary>The highest w:numId and w:abstractNumId the part and <see cref="Add"/> define (0 when none): new lists take ids above them.</summary>
    public (int NumId, int AbstractNumId) MaxIds
    {
        get
        {
            int num = 0, abstractNum = 0;
            foreach (int id in _abstractIdByNumId.Keys) num = Math.Max(num, id);
            foreach ((int id, int _) in _levels.Keys) abstractNum = Math.Max(abstractNum, id);
            foreach (int id in _numStyleLinkByAbstractId.Keys) abstractNum = Math.Max(abstractNum, id);
            foreach (int id in _abstractIdByNumId.Values) abstractNum = Math.Max(abstractNum, id);
            if (_slices is { } slices)
            {
                foreach (int id in slices.NumsById.Keys) num = Math.Max(num, id);
                foreach (int id in slices.AbstractNumsById.Keys) abstractNum = Math.Max(abstractNum, id);
            }
            return (num, abstractNum);
        }
    }

    /// <summary>
    /// Whether the save can write new lists into the part: there is none yet, its definitions can be cut out (a damaged one gets them
    /// between its bytes, <see cref="DocxNumberingPartSlices.With"/>), or it parses whole.
    /// </summary>
    private bool TakesLists => _takesLists ??= _slices is not null || (_partBytes is null ? _partRoot : WholeRoot(_partBytes)) is var root
                                               && (root is null ? _partBytes is null : root.Name.Namespace == W);
    private bool? _takesLists;

    private static XElement? WholeRoot(byte[] part)
    {
        try { return XDocument.Load(new MemoryStream(part, writable: false)).Root; }
        catch (System.Xml.XmlException) { return null; }
    }

    /// <summary>
    /// A list the document gets while it is edited (a pasted list): its w:abstractNum and w:num, known at once to every label
    /// resolved after this (the save writes them into numbering.xml). Their ids must be free (<see cref="MaxIds"/>).
    /// </summary>
    /// <param name="abstractNum">Null: the num is one more of an abstractNum the document has (a list numbered anew).</param>
    /// <exception cref="Docx.DocxEditRefusedException">The save could not write the list into this part (<see cref="TakesLists"/>).</exception>
    public void Add(XElement? abstractNum, XElement num)
    {
        if (!TakesLists)
            throw new Docx.DocxEditRefusedException("The document's list definitions (numbering.xml) are damaged or not in the transitional WordprocessingML namespace: no new list can be added to them.",
                                                    Docx.DocxEditRefusal.Lists);
        if (DocxStyleCascade.TwipsAttribute(abstractNum, "abstractNumId") is { } abstractId) _loadedAbstractNums.Add(abstractId);
        if (DocxStyleCascade.TwipsAttribute(num, "numId") is { } numId) (_, _added[numId]) = (_loadedNums.Add(numId), num);
        if (abstractNum is not null) ReadAbstractNum(abstractNum);
        ReadNum(num);
    }

    /// <summary>The w:num elements <see cref="Add"/> brought, by w:numId.</summary>
    private readonly Dictionary<int, XElement> _added = new();

    /// <summary>The list came with <see cref="Add"/>, not with the file.</summary>
    public bool IsAdded(int numId) => _added.ContainsKey(numId);

    /// <summary>A w:num as the document has it (the last of its id, which counts), for a copy; null for none.</summary>
    public XElement? NumOf(int numId)
    {
        if (_added.TryGetValue(numId, out XElement? added)) return added;
        if (_slices is not null)
            return _slices.NumsById.TryGetValue(numId, out List<DocxNumberingPartSlices.Slice>? slices) ? _slices.Parse(slices[slices.Count - 1]) : null;
        XElement? root = _partRoot ?? (_partBytes is null ? null
            : WordDocumentXml.LoadPartKeepingContentBeforeFirstError(() => new MemoryStream(_partBytes, writable: false))?.Root);
        return root?.Elements(W + "num").LastOrDefault(num => DocxStyleCascade.TwipsAttribute(num, "numId") == numId);
    }

    /// <summary>
    /// The list LibreOffice makes the document's chapter numbering and the paragraph styles of its levels; (-1, none) when no list fits
    /// (sw/source/writerfilter/dmapper/NumberingManager.cxx ListsManager::CreateNumberingRules, ListDef::GetChapterNumberingWeight): every level that names a style (w:pStyle)
    /// must have one whose own outline level and list level are that level; each such level counts 1 (8 in list 1), one more for an id that begins with "Heading"; the
    /// first list with the highest count above 5. Reads the definitions the file came with, those with a w:pStyle parsed.
    /// </summary>
    /// <param name="levelsOf">A style's own outline level and list level (null: not given); null for no such style.</param>
    public (int NumId, HashSet<string> Styles) ChapterList(Func<string, (int? Outline, int? ListLevel)?> levelsOf)
    {
        XElement? root = _slices is not null ? null : _partRoot ?? (_partBytes is null ? null
            : WordDocumentXml.LoadPartKeepingContentBeforeFirstError(() => new MemoryStream(_partBytes, writable: false))?.Root);
        bool NamesStyle(DocxNumberingPartSlices.Slice slice) => _slices!.Bytes.AsSpan(slice.Start, slice.Length).IndexOf("w:pStyle"u8) >= 0;
        IEnumerable<XElement> abstractNums = _slices is not null ? _slices.AbstractNumsById.Values.Select(all => all[all.Count - 1]).Where(NamesStyle).Select(_slices.Parse)
            : root?.Elements(W + "abstractNum") ?? [];
        var fitting = new Dictionary<int, (int Levels, int Headings, HashSet<string> Styles)>();
        foreach (XElement abstractNum in abstractNums)
        {
            if (DocxStyleCascade.TwipsAttribute(abstractNum, "abstractNumId") is not { } id) continue;
            var styles = new HashSet<string>(StringComparer.Ordinal);
            int levels = 0, headings = 0;
            bool fits = true;
            foreach (XElement level in abstractNum.Elements(W + "lvl"))
            {
                if ((string?)level.Element(W + "pStyle")?.Attribute(W + "val") is not { } style || levelsOf(style) is not { } own) continue;
                int index = DocxStyleCascade.TwipsAttribute(level, "ilvl") ?? 0;
                if (Math.Min(9, Math.Max(0, own.ListLevel ?? 0)) != index || own.Outline != index) { fits = false; break; }
                styles.Add(style);
                if ((string?)level.Element(W + "numFmt")?.Attribute(W + "val") is "none") continue;
                levels++;
                if (style.StartsWith("Heading", StringComparison.Ordinal)) headings++;
            }
            if (fits && levels > 0) fitting[id] = (levels, headings, styles);
        }
        (int NumId, HashSet<string> Styles) chosen = (-1, []);
        if (fitting.Count == 0) return chosen;
        int highest = 5;
        foreach (int numId in _slices is not null ? _slices.NumsById.Keys : root!.Elements(W + "num").Select(num => DocxStyleCascade.TwipsAttribute(num, "numId") ?? -1))
        {
            EnsureNum(numId);
            if (!_abstractIdByNumId.TryGetValue(numId, out int abstractId) || !fitting.TryGetValue(abstractId, out var held)) continue;
            int weight = held.Levels * (numId == 1 ? 8 : 1) + held.Headings;
            if (weight > highest) (highest, chosen) = (weight, (numId, held.Styles));
        }
        return chosen;
    }

    /// <summary>The abstractNum whose levels and counters a num uses — through w:numStyleLink when the abstractNum is only a link.</summary>
    public int? AbstractIdOf(int numId)
    {
        EnsureNum(numId);
        if (!_abstractIdByNumId.TryGetValue(numId, out int abstractId)) return null;
        EnsureAbstractNum(abstractId);
        if (!_numStyleLinkByAbstractId.ContainsKey(abstractId)) return abstractId;      // the common case: no link, nothing to allocate
        var seen = new HashSet<int> { abstractId };
        while (_numStyleLinkByAbstractId.TryGetValue(abstractId, out string? style))
        {
            int linkedNumId = _numIdOfStyle?.Invoke(style) ?? -1;
            EnsureNum(linkedNumId);
            if (!_abstractIdByNumId.TryGetValue(linkedNumId, out int linkedAbstractId) || !seen.Add(linkedAbstractId)) break;
            abstractId = linkedAbstractId;
            EnsureAbstractNum(abstractId);
        }
        return abstractId;
    }

    /// <summary>The level definition a paragraph of <paramref name="numId"/> uses: the num's lvlOverride/lvl, else the abstract level.</summary>
    public LevelDefinition? LevelOf(int numId, int abstractId, int level)
    {
        EnsureNum(numId);
        EnsureAbstractNum(abstractId);
        return _overrideLevels.TryGetValue((numId, level), out LevelDefinition? own) ? own
             : _levels.TryGetValue((abstractId, level), out LevelDefinition? definition) ? definition : null;
    }

    private readonly Dictionary<(int numId, int abstractId), LevelDefinition?[]> _levelsByList = new();

    /// <summary>All nine levels a num uses (<see cref="LevelOf"/> per level), resolved once per list: the counter asks for them on every list paragraph.</summary>
    public LevelDefinition?[] LevelsOf(int numId, int abstractId)
    {
        if (_levelsByList.TryGetValue((numId, abstractId), out LevelDefinition?[]? levels)) return levels;
        levels = new LevelDefinition?[DocxListCounter.MaxLevels];
        for (int level = 0; level < levels.Length; level++) levels[level] = LevelOf(numId, abstractId, level);
        _levelsByList[(numId, abstractId)] = levels;
        return levels;
    }

    public int? StartOverrideOf(int numId, int level)
    {
        EnsureNum(numId);
        return _startOverridesByNumId.TryGetValue(numId, out var overrides) && overrides.TryGetValue(level, out int start) ? start : null;
    }

    /// <summary>Fills the "%1.%2" pattern of a level with the current counters of all levels; with isLgl every number is decimal.</summary>
    [ThreadStatic] private static StringBuilder? _labelBuilder;

    public string FormatLabel(int numId, int abstractId, int level, int[] counters)
    {
        LevelDefinition?[] levels = LevelsOf(numId, abstractId);
        if (levels[level] is not { } definition) return "•";
        if (definition.Format == "bullet") return definition.Text;          // a symbol-font code: WordSymbolFontBullet, where the label's font is known
        if (definition.Format == "none") return "";
        // one builder per thread, reused: a label per list paragraph made a builder per paragraph
        StringBuilder label = (_labelBuilder ??= new StringBuilder(32)).Clear();
        AppendLabel(label, levels, definition, level, counters);
        return label.ToString();
    }

    /// <summary><see cref="FormatLabel"/> appended to <paramref name="label"/> (no string of its own).</summary>
    public void AppendLabel(StringBuilder label, int numId, int abstractId, int level, int[] counters)
    {
        LevelDefinition?[] levels = LevelsOf(numId, abstractId);
        if (levels[level] is not { } definition) { label.Append('•'); return; }
        if (definition.Format == "bullet") { label.Append(definition.Text); return; }
        if (definition.Format == "none") return;
        AppendLabel(label, levels, definition, level, counters);
    }

    private void AppendLabel(StringBuilder label, LevelDefinition?[] levels, LevelDefinition definition, int level, int[] counters)
    {
        for (int i = 0; i < definition.Text.Length; i++)
        {
            char c = definition.Text[i];
            if (c == '%' && i + 1 < definition.Text.Length && definition.Text[i + 1] is >= '1' and <= '9')
            {
                int placeholderLevel = definition.Text[i + 1] - '1';
                string format = definition.IsLegal ? "decimal"
                              : placeholderLevel == level ? definition.Format : levels[placeholderLevel]?.Format ?? "decimal";
                label.Append(FormatNumber(counters[placeholderLevel], format));
                i++;
            }
            else label.Append(c);
        }
    }

    /// <summary>The font a level's w:rPr/w:rFonts names for its label (ascii, else hAnsi, else cs).</summary>
    public static string? FontOf(XElement? runProperties)
    {
        XElement? fonts = runProperties?.Element(W + "rFonts");
        return (string?)fonts?.Attribute(W + "ascii") ?? (string?)fonts?.Attribute(W + "hAnsi");
    }

    /// <summary>
    /// A counter in an ECMA-376 ST_NumberFormat (17.18.59). Every result was compared with Word 16's own ListFormat.ListString
    /// (test-data/word-lists, ListNumberFormatsFidelityTest); formats not listed here (CJK / Korean / Thai / Vietnamese
    /// counting words, kana orders) show decimal, as LibreOffice does for numbering types it lacks.
    /// </summary>
    public static string FormatNumber(int value, string format) => FormatCycled(CycleOf(format) is var cycle and > 0 && value > cycle ? (value - 1) % cycle + 1 : value, format);

    /// <summary>
    /// After how many numbers Word starts the format again (0: never): a letter stands at most 30 times, the Hebrew and Arabic formats
    /// have 392 numbers, roman ones 32,767. Word 16's ListString at 27 starts from 520 to 2,147,483,647
    /// (scripts/word-list-label-limits-probe.ps1, test-data/word-lists/list-label-limits-v1.expected.txt).
    /// </summary>
    private static int CycleOf(string format) => format switch
    {
        "lowerLetter" or "upperLetter" => 30 * 26,
        "russianLower" or "russianUpper" => 30 * RussianLetters.Length,
        "thaiLetters" => 30 * ThaiLetters.Length,
        "chicago" => 30 * 4,
        "hebrew1" or "hebrew2" or "arabicAlpha" or "arabicAbjad" => 392,
        "lowerRoman" or "upperRoman" => 32767,
        _ => 0,
    };

    private static string FormatCycled(int value, string format) => format switch
    {
        // Where Word and LibreOffice draw the same labels, the shared LibreOffice formatter draws them (ListNumberingTypes):
        // Word's letters repeat (CHARS_*_LETTER_N), its roman numerals are toRoman's (4000 = MMMM), its ordinals,
        // zero-padded, Devanagari and Korean digit formats are TEXT_NUMBER, ARABIC_ZERO*, NUMBER_INDIC_DEVANAGARI and
        // NUMBER_DIGITAL_KO / NUMBER_DIGITAL2_KO (checked against Word in test-data/word-lists, against LibreOffice in odt-lists)
        "lowerLetter" => Html.ListNumberingTypes.Format(value, Html.ListNumberingType.CharsLowerLetterN),
        "upperLetter" => Html.ListNumberingTypes.Format(value, Html.ListNumberingType.CharsUpperLetterN),
        "lowerRoman" => Roman(value).ToLowerInvariant(),
        "upperRoman" => Roman(value),
        // Word's footnote symbols (the Footnote and Endnote dialog's "*, †, ‡, §"): LibreOffice SYMBOL_CHICAGO, the four repeated
        // (i18npool defaultnumberingprovider.cxx table_Chicago, lcl_formatChars1: **, †† after §), as Word's
        "chicago" => Html.ListNumberingTypes.Format(value, Html.ListNumberingType.SymbolChicago),
        "hebrew1" => HebrewNumeral(value),
        "hebrew2" => HebrewLetters(value),
        "decimalZero" => value <= 0 ? value.ToString("00") : Html.ListNumberingTypes.Format(value, Html.ListNumberingType.ArabicZero),
        "none" => "",
        "ordinal" => value <= 0 ? value.ToString() + EnglishOrdinalSuffix(value) : Html.ListNumberingTypes.Format(value, Html.ListNumberingType.TextNumber),
        "cardinalText" => value < 0 ? value.ToString() : Capitalize(Fields.WordFieldFormat.CardinalText(value)),
        "ordinalText" => value < 0 ? value.ToString() : Capitalize(Fields.WordFieldFormat.OrdinalText(value)),
        "decimalFullWidth" or "decimalFullWidth2" => Digits(value, (char)0xFF10),
        "hindiNumbers" => value <= 0 ? Digits(value, (char)0x0966) : Html.ListNumberingTypes.Format(value, Html.ListNumberingType.NumberIndicDevanagari),
        "thaiNumbers" => Digits(value, (char)0x0E50),
        "ideographDigital" or "japaneseDigitalTenThousand" => Digits(value, '\0', IdeographDigits),
        "taiwaneseDigital" => Digits(value, '\0', (char)0x25CB + IdeographDigits.Substring(1)),     // Word 16: 10 = one + white circle
        "koreanDigital2" => value <= 0 ? Digits(value, '\0', (char)0x96F6 + IdeographDigits.Substring(1))       // Word 16: 10 = one + U+96F6
            : Html.ListNumberingTypes.Format(value, Html.ListNumberingType.NumberDigital2Ko),
        "decimalEnclosedCircle" or "decimalEnclosedCircleChinese" => value is >= 1 and <= 20 ? ((char)(0x2460 + value - 1)).ToString() : value.ToString(),
        "decimalEnclosedFullstop" => value is >= 1 and <= 20 ? ((char)(0x2488 + value - 1)).ToString() : value.ToString(),
        "decimalEnclosedParen" => value is >= 1 and <= 20 ? ((char)(0x2474 + value - 1)).ToString() : value.ToString(),
        "ideographEnclosedCircle" => value is >= 1 and <= 10 ? ((char)(0x3220 + value - 1)).ToString() : value.ToString(),
        "ideographTraditional" => Cycle(value, HeavenlyStems),
        "ideographZodiac" => Cycle(value, EarthlyBranches),
        "ideographZodiacTraditional" => value <= 0 ? value.ToString()
            : HeavenlyStems[(value - 1) % 10].ToString() + EarthlyBranches[(value - 1) % 12],
        "numberInDash" => "- " + value + " -",
        "russianLower" => RepeatedLetters(value, RussianLetters, toUpper: false),
        "russianUpper" => RepeatedLetters(value, RussianLetters, toUpper: true),
        "thaiLetters" => RepeatedLetters(value, ThaiLetters, toUpper: false),
        "arabicAlpha" => RepeatedLetters(value, ArabicAlphaLetters, toUpper: false, joinerAfter: (char)0x200C),
        "arabicAbjad" => RepeatedLetters(value, ArabicAbjadLetters, toUpper: false, joinerBefore: (char)0x200C),
        _ => Html.WordListNumberScripts.Format(value, format) ?? value.ToString(),
    };

    // Word 16 (ListString): 10 = U+4E00 U+3007, 1234 = one two three four - each decimal digit as an ideograph
    private static readonly string IdeographDigits = "〇一二三四五六七八九";
    private static readonly string HeavenlyStems = "甲乙丙丁戊己庚辛壬癸";
    private static readonly string EarthlyBranches = "子丑寅卯辰巳午未申酉戍亥";
    // Word's Russian list letters: 29 (no yo, short i, hard / soft sign): 10 = ka, 27 = e, 50 = kha kha
    private static readonly string RussianLetters = "абвгдежзиклмнопрстуфхцчшщыэюя";
    // LibreOffice defaultnumberingprovider.cxx:103 table_Alphabet_th less the two vowels U+0E24 / U+0E26: Word repeats after 41 (50 = 9th letter twice)
    private static readonly string ThaiLetters = "กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ";
    // defaultnumberingprovider.cxx:89 table_Alphabet_ar / :96 table_Alphabet_ar_abjad (Word repeats the letter; ZWNJ after / before each, as its ListString)
    private static readonly string ArabicAlphaLetters = "أبتثجحخدذرزسشصضطظعغفقكلمنهوي";
    private static readonly string ArabicAbjadLetters = "أبجدهوزحطيكلمنسعفصقرشتثخذضظغ";

    private static string Digits(int value, char zero, string? digits = null)
    {
        string plain = value.ToString(System.Globalization.CultureInfo.InvariantCulture);
        var result = new StringBuilder(plain.Length);
        foreach (char c in plain) result.Append(c is >= '0' and <= '9' ? (digits is null ? (char)(zero + (c - '0')) : digits[c - '0']) : c);
        return result.ToString();
    }

    private static string Cycle(int value, string symbols) => value <= 0 ? value.ToString() : symbols[(value - 1) % symbols.Length].ToString();

    /// <summary>Word's letter lists: the letter of (n - 1) mod count, written (n - 1) / count + 1 times.</summary>
    private static string RepeatedLetters(int value, string letters, bool toUpper, char joinerAfter = '\0', char joinerBefore = '\0')
    {
        if (value <= 0) return "";
        char letter = letters[(value - 1) % letters.Length];
        if (toUpper) letter = char.ToUpperInvariant(letter);
        int repeat = (value - 1) / letters.Length + 1;
        var result = new StringBuilder(repeat * 2);
        for (int i = 0; i < repeat; i++)
        {
            if (joinerBefore != '\0') result.Append(joinerBefore);
            result.Append(letter);
            if (joinerAfter != '\0') result.Append(joinerAfter);
        }
        return result.ToString();
    }

    private static string EnglishOrdinalSuffix(int value)
    {
        int lastTwo = Math.Abs(value) % 100;
        if (lastTwo is >= 11 and <= 13) return "th";
        return (Math.Abs(value) % 10) switch { 1 => "st", 2 => "nd", 3 => "rd", _ => "th" };
    }

    private static string Capitalize(string text) => text.Length == 0 ? text : char.ToUpperInvariant(text[0]) + text.Substring(1);

    private static string Roman(int value)
    {
        if (value <= 0) return value.ToString();
        return Html.ListNumberingTypes.Roman(value);
    }

    private static readonly string[] HebrewOnes = ["", "א", "ב", "ג", "ד", "ה", "ו", "ז", "ח", "ט"];
    private static readonly string[] HebrewTens = ["", "י", "כ", "ל", "מ", "נ", "ס", "ע", "פ", "צ"];
    private static readonly string[] HebrewHundreds = ["", "ק", "ר", "ש", "ת", "תק", "תר", "תש", "תת", "תתק"];

    /// <summary>
    /// Word's hebrew1: gematria letters (טו / טז for 15 / 16) with no geresh or gershayim, cycling after 392 — what
    /// Word 16 shows (ListFormat.ListString of synthetic lists, 2026-10-28: 11 → יא, 15 → טו, 115 → קטו, 500 → קח,
    /// 1000 → רטז, 5784 → רצו).
    /// </summary>
    public static string HebrewNumeral(int value)
    {
        if (value <= 0) return value.ToString();
        value = (value - 1) % 392 + 1;
        var letters = new StringBuilder();
        letters.Append(HebrewHundreds[value / 100]);
        int tensAndOnes = value % 100;
        if (tensAndOnes == 15) letters.Append("טו");
        else if (tensAndOnes == 16) letters.Append("טז");
        else letters.Append(HebrewTens[tensAndOnes / 10]).Append(HebrewOnes[tensAndOnes % 10]);
        return letters.ToString();
    }

    /// <summary>Word's hebrew2 list format: one TAV per full 22, then the letter (Word 16 ListString: 27 = TAV HE, 50 = TAV TAV VAV, 100 = four TAV + LAMED).</summary>
    public static string HebrewLetters(int value)
    {
        if (value <= 0) return "";
        const string alphabet = "אבגדהוזחטיכלמנסעפצקרשת";
        return new string(alphabet[21], (value - 1) / alphabet.Length) + alphabet[(value - 1) % alphabet.Length];
    }

}
