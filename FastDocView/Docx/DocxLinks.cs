using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// The links of a paragraph as its text is edited: w:hyperlink (ECMA-376 Part 1 §17.16.22) and a simple field whose code is HYPERLINK
/// (w:fldSimple, §17.16.19). A link's text is ordinary text of the paragraph, as in LibreOffice, whose import makes every one of
/// them a character attribute over the text and no field (sw/source/writerfilter/dmapper/DomainMapper_Impl.cxx PopFieldContext
/// sets HyperLinkURL on the range): its runs count in the paragraph's offsets, take formatting and are typed in. The
/// link stays one element whatever its runs get (sw/source/core/txtnode/thints.cxx BuildPortions splits only formatting against
/// formatting, never RES_TXTATR_INETFMT). A link that holds a field's code (a table of contents' entry with its PAGEREF) is left
/// whole, its text not counted: the text beside it is found and typed in, and a deletion that runs over it takes it (<see cref="LeftWhole"/>). Side by side with LibreOffice: NOTES.md "Text inside links".
/// </summary>
internal static class DocxLinks
{
    /// <summary>One link of a paragraph: its element's place, its runs [FirstRun, EndRun) and their text [TextStart, TextEnd).</summary>
    internal readonly record struct Link(int Start, int End, int FirstRun, int EndRun, int TextStart, int TextEnd);

    private static readonly Regex HyperlinkCode = new(@"\s(?:[A-Za-z_][\w.-]*:)?instr\s*=\s*(?:""\s*HYPERLINK(?=[\s""&\\])|'\s*HYPERLINK(?=[\s'&\\]))",
                                                      RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

    /// <summary>False: the paragraph surely holds no link (most paragraphs, one with a page number too; a search, no tags read).</summary>
    public static bool MayHold(string paragraphXml) =>
        paragraphXml.IndexOf("hyperlink", StringComparison.Ordinal) >= 0 || (paragraphXml.IndexOf("fldSimple", StringComparison.Ordinal) >= 0 && paragraphXml.IndexOf("HYPERLINK", StringComparison.OrdinalIgnoreCase) >= 0);

    /// <summary>Whether the element at tags[<paramref name="index"/>] is a link whose runs are the paragraph's text.</summary>
    public static bool IsLink(string xml, List<DocxEditXmlTag> tags, int index) => IsLinkElement(xml, tags, index) && !HoldsCode(tags, index);

    /// <summary>A link's element, whatever its runs hold.</summary>
    internal static bool IsLinkElement(string xml, List<DocxEditXmlTag> tags, int index) =>
        tags[index].Kind == DocxEditXmlTagKind.Open && tags[index].Prefix == tags[0].Prefix
        && (tags[index].LocalName == "hyperlink" || (tags[index].LocalName == "fldSimple" && HyperlinkCode.IsMatch(xml.Substring(tags[index].Start, tags[index].End - tags[index].Start))));

    /// <summary>Whether a run of the link itself (not of a link in it) holds a field's code or a tracked deletion.</summary>
    private static bool HoldsCode(List<DocxEditXmlTag> tags, int link)
    {
        foreach (int run in DocxEditXmlTags.ChildrenOf(tags, link))
            if (tags[run].LocalName == "r" && tags[run].Prefix == tags[0].Prefix && tags[run].Kind == DocxEditXmlTagKind.Open)
                foreach (int part in DocxEditXmlTags.ChildrenOf(tags, run))
                    if (tags[part].LocalName is "fldChar" or "instrText" or "delText" or "delInstrText") return true;
        return false;
    }

    /// <summary>The runs under tags[<paramref name="parent"/>], those of its links in their place, as indexes of their tags.</summary>
    public static void AddRuns(string xml, List<DocxEditXmlTag> tags, int parent, List<int> runs)
    {
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, parent))
        {
            if (tags[child].LocalName == "r" && tags[child].Prefix == tags[0].Prefix) runs.Add(child);
            else if (IsLink(xml, tags, child)) AddRuns(xml, tags, child, runs);
        }
    }

    /// <summary>Where the paragraph's links of any kind are in its XML.</summary>
    public static List<(int start, int end)> Spans(string xml, List<DocxEditXmlTag> tags, Func<int, bool>? isLinkField = null)
    {
        var spans = new List<(int, int)>();
        if (!MayHold(xml)) return spans;
        for (int i = 1; i < tags.Count; i++)
            if (IsLinkElement(xml, tags, i) && (isLinkField is null || DocxNoteFields.NumberOf(xml, tags[i]) is not (>= 0 and var number) || isLinkField(number))) spans.Add((tags[i].Start, tags[DocxEditXmlTags.CloseOf(tags, i)].End));
        return spans;
    }

    /// <summary>The paragraph's links, an outer one before those in it; <paramref name="runs"/> as <see cref="DocxRunEditor.Runs"/> reads them.</summary>
    public static List<Link> Of(string xml, List<(int start, int end, string text)> runs)
    {
        var links = new List<Link>();
        if (!MayHold(xml)) return links;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        void Add(int parent)
        {
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, parent))
            {
                if (!IsLink(xml, tags, child)) continue;
                int start = tags[child].Start, end = tags[DocxEditXmlTags.CloseOf(tags, child)].End, first = 0, position = 0;
                while (first < runs.Count && runs[first].start < start) position += runs[first++].text.Length;
                int last = first, textEnd = position;
                while (last < runs.Count && runs[last].end <= end) textEnd += runs[last++].text.Length;
                links.Add(new Link(start, end, first, last, position, textEnd));
                Add(child);
            }
        }
        if (tags[0].Kind == DocxEditXmlTagKind.Open) Add(0);
        return links;
    }

    /// <summary>
    /// The links left whole (<see cref="HoldsCode"/>), the outermost ones, with their place in the paragraph's text, where they
    /// have no length: what a deletion over that place takes with it (LibreOffice: such a link is text and fields like any
    /// other, deleted with the range: sw/source/core/doc/DocumentContentOperationsManager.cxx DeleteRangeImplImpl erases the ends' text and
    /// deletes the paragraphs between whole). <c>IsBalanced</c>: every
    /// field in it starts and ends in it, so nothing outside is left half.
    /// </summary>
    public static List<(int Start, int End, int Position, bool IsBalanced)> LeftWhole(string xml, List<(int start, int end, string text)> runs)
    {
        var found = new List<(int, int, int, bool)>();
        if (!MayHold(xml) || (xml.IndexOf("fldChar", StringComparison.Ordinal) < 0 && xml.IndexOf("instrText", StringComparison.Ordinal) < 0 && xml.IndexOf("delText", StringComparison.Ordinal) < 0
                              && xml.IndexOf("delInstrText", StringComparison.Ordinal) < 0)) return found;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        void Add(int parent)
        {
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, parent))
            {
                if (IsLink(xml, tags, child)) { Add(child); continue; }
                if (!IsLinkElement(xml, tags, child)) continue;
                int close = DocxEditXmlTags.CloseOf(tags, child), start = tags[child].Start, position = 0, depth = 0;
                bool isBalanced = true;
                foreach ((int runStart, int runEnd, string text) in runs) if (runEnd <= start) position += text.Length;
                for (int i = child + 1; i < close; i++)
                {
                    if (tags[i].LocalName != "fldChar" || tags[i].Kind == DocxEditXmlTagKind.Close) continue;
                    string tag = xml.Substring(tags[i].Start, tags[i].End - tags[i].Start);
                    if (FieldBegin.IsMatch(tag)) depth++;
                    else if (FieldEnd.IsMatch(tag) && --depth < 0) isBalanced = false;
                }
                found.Add((start, tags[close].End, position, isBalanced && depth == 0));
            }
        }
        if (tags[0].Kind == DocxEditXmlTagKind.Open) Add(0);
        return found;
    }

    private static readonly Regex FieldBegin = new(@"fldCharType\s*=\s*[""']begin[""']", RegexOptions.CultureInvariant), FieldEnd = new(@"fldCharType\s*=\s*[""']end[""']", RegexOptions.CultureInvariant);

    /// <summary>
    /// Where text put in at <paramref name="offset"/>, which run <paramref name="run"/> would take, leaves the links it stands at the
    /// edge of: before the first character or after the last one of a link is outside it, only between two of its characters inside
    /// (LibreOffice: sw/source/core/txtnode/txtatr2.cxx SwTextAttrNesting sets DontExpand, LockExpandFlag and DontExpandStartAttr on a link).
    /// <paramref name="typedOver"/>: the text takes the place of a selection, and then a link that ends there goes on
    /// (wrtsh1.cxx SwWrtShell::Insert passes bDeleted, editsh.cxx Insert2 makes it FORCEHINTEXPAND, ndtxt.cxx Update then lengthens every
    /// attribute that ends there) - a link just before the selection too, not only one it ends in. -1: it stays in the run.
    /// </summary>
    public static int OutsideAt(List<Link> links, int run, int offset, bool typedOver)
    {
        int place = -1;
        for (int i = links.Count - 1; i >= 0; i--)      // from the innermost out
        {
            Link link = links[i];
            if (run < link.FirstRun || run >= link.EndRun) continue;
            if (offset == link.TextStart) place = link.Start;
            else if (offset == link.TextEnd && !typedOver) place = link.End;
            else break;
        }
        return place;
    }

    /// <summary>The run properties (a whole w:rPr) text beside a link has: the link's run's, but its character style - the link's own look. Null: none.</summary>
    public static string? PropertiesOutside(string? runProperties)
    {
        if (runProperties is null) return null;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(runProperties);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return null;
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, 0);
        int style = children.FindIndex(child => tags[child].LocalName == "rStyle" && tags[child].Prefix == tags[0].Prefix);
        if (style < 0) return runProperties;
        if (children.Count == 1) return null;
        return runProperties.Remove(tags[children[style]].Start, tags[DocxEditXmlTags.CloseOf(tags, children[style])].End - tags[children[style]].Start);
    }

    /// <summary>
    /// The paragraph after a deletion, or a half of a split one, without the links that have nothing left (LibreOffice: an emptied RES_TXTATR_INETFMT is taken
    /// away, sw/source/core/txtnode/ndtxt.cxx EraseText and GCAttr): their marks (a bookmark's ends, ...) stay in their place,
    /// their empty runs go - one stays, without the link's character style, when the paragraph has no other run to type in.
    /// </summary>
    public static string WithoutEmptied(string paragraphXml)
    {
        if (!MayHold(paragraphXml)) return paragraphXml;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return paragraphXml;
        List<int> runs = DocxRunEditor.RunIndexes(paragraphXml, tags);
        var emptied = new List<int>();
        void Find(int parent)
        {
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, parent))
            {
                if (!IsLink(paragraphXml, tags, child)) continue;
                if (HoldsNothing(paragraphXml, tags, child)) emptied.Add(child);      // with the links in it
                else Find(child);
            }
        }
        Find(0);
        if (emptied.Count == 0) return paragraphXml;
        bool keepsRun = runs.All(run => emptied.Any(link => link < run && run < DocxEditXmlTags.CloseOf(tags, link)));
        var result = new StringBuilder(paragraphXml.Length);
        int copied = 0;
        foreach (int link in emptied)
        {
            int close = DocxEditXmlTags.CloseOf(tags, link);
            result.Append(paragraphXml, copied, tags[link].Start - copied);
            copied = tags[close].End;
            for (int i = link + 1; i < close; i++)
            {
                if (tags[i].Kind == DocxEditXmlTagKind.Close || IsLink(paragraphXml, tags, i)) continue;
                int end = DocxEditXmlTags.CloseOf(tags, i);
                if (tags[i].LocalName == "r")
                {
                    if (keepsRun)
                    {
                        string? properties = i + 1 < end ? PropertiesOutside(paragraphXml.Substring(tags[i + 1].Start, tags[DocxEditXmlTags.CloseOf(tags, i + 1)].End - tags[i + 1].Start)) : null;
                        result.Append($"<{tags[0].Prefix}r>{properties}</{tags[0].Prefix}r>");
                        keepsRun = false;
                    }
                }
                else if (tags[i].LocalName != "fldData") result.Append(paragraphXml, tags[i].Start, tags[end].End - tags[i].Start);
                i = end;
            }
        }
        return result.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
    }

    /// <summary>Whether the link's element holds only runs without content (at most their w:rPr) and marks between runs.</summary>
    private static bool HoldsNothing(string xml, List<DocxEditXmlTag> tags, int link)
    {
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, link))
            switch (tags[child].LocalName)
            {
                case "r" when tags[child].Kind == DocxEditXmlTagKind.Empty || DocxEditXmlTags.ChildrenOf(tags, child).All(part => tags[part].LocalName == "rPr"): break;
                case "hyperlink" or "fldSimple" when IsLink(xml, tags, child) && HoldsNothing(xml, tags, child): break;
                case "fldData" or "bookmarkStart" or "bookmarkEnd" or "proofErr" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd": break;
                default: return false;
            }
        return true;
    }

    /// <summary>
    /// What is under tags[<paramref name="parent"/>] (its w:pPr left out) before the run at tags[<paramref name="boundary"/>] and from it on
    /// (-1: all before). A link the boundary falls inside becomes two, each with the link's start tag: both halves are the link
    /// (LibreOffice: ndtxt.cxx CutImpl gives the second node a copy of an attribute that spans the split).
    /// </summary>
    public static (string Before, string After) Cut(string xml, List<DocxEditXmlTag> tags, int parent, int boundary)
    {
        var before = new StringBuilder();
        var after = new StringBuilder();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, parent))
        {
            if (parent == 0 && tags[child].LocalName == "pPr" && tags[child].Prefix == tags[0].Prefix) continue;
            int close = DocxEditXmlTags.CloseOf(tags, child), start = tags[child].Start, end = tags[close].End;
            if (boundary < 0 || close < boundary) { before.Append(xml, start, end - start); continue; }
            if (child < boundary)
            {
                var inside = new List<int>();
                AddRuns(xml, tags, child, inside);
                if (inside[0] != boundary)
                {
                    (string first, string second) = Cut(xml, tags, child, boundary);
                    string open = xml.Substring(start, tags[child].End - start), shut = xml.Substring(tags[close].Start, end - tags[close].Start);
                    before.Append(open).Append(first).Append(shut);
                    after.Append(open).Append(second).Append(shut);
                    continue;
                }
            }
            after.Append(xml, start, end - start);
        }
        return (before.ToString(), after.ToString());
    }
}
