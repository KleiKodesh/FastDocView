using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The caret beside what counts no text (<see cref="DocxParagraphEdit.PlacesBefore"/>): every kind alone, in pairs and three in a row, in runs of their own and sharing one, in links and beside fields;
/// typed text, Enter, pasted lines, deletions, a table and a note at every place among them, each compared with a plain walk in which every one is a character, as LibreOffice's text has them
/// (ndtxt.cxx SwTextNode::InsertText). Then the same through a document (a paragraph, a cell, a note, a header), undone, redone and replayed from its journal.
/// </summary>
public static class DocxCaretPlacesTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"";
    private const string Look = "<w:rPr><w:b/></w:rPr>";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };
    private static string R(string content) => $"<w:r>{Look}{content}</w:r>";

    /// <summary>What a run holds, by letter: characters are lower case a-e, things upper case.</summary>
    private static readonly Dictionary<char, string> InRun = new()
    {
        ['P'] = "<w:drawing><wp:inline><wp:docPr id=\"1\" name=\"p\"/></wp:inline></w:drawing>", ['S'] = "<w:sym w:font=\"Symbol\" w:char=\"F0B7\"/>", ['H'] = "<w:noBreakHyphen/>", ['Y'] = "<w:softHyphen/>",
        ['T'] = "<w:ptab w:relativeTo=\"margin\" w:alignment=\"right\" w:leader=\"none\"/>", ['G'] = "<w:pgNum/>",
        ['U'] = "<w:ruby><w:rubyPr/><w:rt><w:r><w:t>q</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>q</w:t></w:r></w:rubyBase></w:ruby>",
    };
    /// <summary>What stands beside runs.</summary>
    private static readonly Dictionary<char, string> BesideRuns = new()
    {
        ['N'] = "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>",
        ['C'] = "<w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent><w:r><w:t>q</w:t></w:r></w:sdtContent></w:sdt>", ['M'] = "<w:smartTag w:element=\"q\"><w:r><w:t>q</w:t></w:r></w:smartTag>",
        ['X'] = "<w:customXml w:element=\"q\"><w:r><w:t>q</w:t></w:r></w:customXml>", ['D'] = "<w:bdo w:val=\"rtl\"><w:r><w:t>q</w:t></w:r></w:bdo>", ['O'] = "<m:oMath><m:r><m:t>q</m:t></m:r></m:oMath>",
        ['I'] = "<w:ins w:id=\"6\" w:author=\"A\"><w:r><w:t>q</w:t></w:r></w:ins>", ['V'] = "<w:moveTo w:id=\"8\" w:author=\"A\"><w:r><w:t>q</w:t></w:r></w:moveTo>",
        // a field: one character of the text
        ['f'] = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> SEQ q </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>q</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>",
        // no place of their own
        ['.'] = "<w:r><w:drawing><wp:anchor><wp:docPr id=\"2\" name=\"f\"/></wp:anchor></w:drawing></w:r>", ['['] = "<w:bookmarkStart w:id=\"3\" w:name=\"m\"/>", [']'] = "<w:bookmarkEnd w:id=\"3\"/>", ['>'] = "<w:commentRangeEnd w:id=\"5\"/>",
    };
    private const string Things = "PSHYTGUNCMXDOIV", Kept = "IV";
    private static bool IsThing(char atom) => Things.IndexOf(atom) >= 0;
    private static bool HasPlace(char atom) => IsThing(atom) || char.IsLower(atom) || atom == '\n';
    /// <summary>A link as '(' ... ')', '{' ... '}' runs sharing one w:r.</summary>
    private static string Xml(string atoms)
    {
        var xml = new StringBuilder();
        bool shares = false;
        foreach (char atom in atoms)
            if (atom == '{') { xml.Append("<w:r>" + Look); shares = true; }
            else if (atom == '}') { xml.Append("</w:r>"); shares = false; }
            else if (atom == '(') xml.Append("<w:hyperlink r:id=\"rId9\">");
            else if (atom == ')') xml.Append("</w:hyperlink>");
            else if (BesideRuns.TryGetValue(atom, out string? held)) xml.Append(held);
            else
            {
                string content = InRun.TryGetValue(atom, out string? made) ? made : $"<w:t>{atom}</w:t>";
                xml.Append(shares ? content : R(content));
            }
        return $"<w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr>{xml}</w:p>";
    }

    /// <summary>The paragraphs' letters: characters, things and what has no place, '\n' between two.</summary>
    private static string Letters(string xml)
    {
        foreach (KeyValuePair<char, string> thing in BesideRuns) xml = xml.Replace(thing.Value, $"\u0001{thing.Key}");
        xml = Regex.Replace(xml, "<w:footnoteReference[^>]*>", "\u0001N");
        foreach (KeyValuePair<char, string> thing in InRun) xml = xml.Replace(thing.Value, $"\u0001{thing.Key}");
        string letters = Regex.Replace(xml, "<[^>]*>|\u0001", tag => tag.Value == "</w:p>" ? "\n" : "");
        return letters.EndsWith('\n') ? letters.Substring(0, letters.Length - 1) : letters;
    }

    private static string Placed(string letters) => string.Concat(letters.Where(HasPlace));
    private static string Unplaced(string letters) => string.Concat(letters.Where(atom => atom is '.' or '[' or ']' or '>').OrderBy(atom => atom));

    /// <summary>Every place of a paragraph: its index among all that has one, the offset in the text, and how many things there are before it.</summary>
    private static List<(int Offset, int Places)> PlacesOf(string placed)
    {
        var places = new List<(int, int)> { (0, 0) };
        int offset = 0, before = 0;
        foreach (char atom in placed) { if (IsThing(atom)) before++; else (offset, before) = (offset + 1, 0); places.Add((offset, before)); }
        return places;
    }

    private static int _checks, _wrong;
    private static void Check(string what, string held, string expected, Func<string> made, string? unplaced = null)
    {
        _checks++;
        string xml;
        try { xml = made(); } catch (Exception exception) { xml = $"<w:p><w:r><w:t>{exception.GetType().Name} {exception.Message}</w:t></w:r></w:p>"; }
        string letters = Letters(xml);
        bool isRight = Placed(letters) == expected && (unplaced is null || Unplaced(letters) == Unplaced(unplaced)) && !xml.Contains("fdvPlace") && !xml.Contains('\uE001')
            && !Regex.IsMatch(xml, "<w:hyperlink[^>]*></w:hyperlink>");
        if (isRight || ++_wrong > 12) return;
        TestReport.Check(false, $"{what} of {held}: {letters.Replace("\n", "/")}, not {expected.Replace("\n", "/")}: {xml}");
    }

    private static readonly string[][] Texts = [["x"], ["", ""], ["x", "y"], ["", "x", ""], ["xx", "y", "z"]];

    public static void Run()
    {
        TestReport.Step("The caret beside what counts no text");
        (_checks, _wrong) = (0, 0);
        var paragraphs = new List<string> { "" };
        foreach (char one in Things)
        {
            paragraphs.AddRange([$"{one}", $"a{one}", $"{one}b", $"a{one}b", $"a{one}{one}{one}b", $"a(b{one})c", $"a({one}b)c", $"a({one})c", $"a[{one}]b", $"a.{one}.b", $"{one}.", $"f{one}b", $"a{one}f", $"f{one}", $"[a{one}>b]"]);
            if (InRun.ContainsKey(one)) paragraphs.AddRange([$"{{a{one}b}}", $"{{{one}a}}", $"{{a{one}}}", $"{{a{one}{one}b}}", $"(a{{a{one}b}})", $"{{a{one}}}{one}b"]);
            foreach (char other in Things) paragraphs.Add($"a{one}{other}b");
        }
        paragraphs.AddRange(["aPNSb", "aCNIb", "aSCSf", "PNC", "NNN", "IaI"]);
        foreach (string held in paragraphs) Everywhere(held);
        TestReport.Check(_wrong == 0, $"{_checks} edits at every place of {paragraphs.Count} paragraphs land on the side told ({_wrong} do not)");
        Plain();
        Drawn(paragraphs);
        Beside();
        Looks();
        InDocument(big: false);
        InDocument(big: true);
        Told();
        Letter();
    }

    /// <summary>What the page reads of a drawn paragraph: a letter for each character, '|' for each mark, nothing of what is in one.</summary>
    private static string ReadOffPage(string html)
    {
        var read = new StringBuilder();
        var open = new Stack<bool>();      // of each element around: whether what is in it is passed over
        foreach (Match part in Regex.Matches(html, "<(?<shut>/)?(?<name>[a-zA-Z][\\w-]*)(?<rest>[^>]*)>|(?<text>[^<]+)"))
        {
            bool isPassed = open.Count > 0 && open.Peek();
            if (part.Groups["text"].Success) { if (!isPassed) read.Append(System.Net.WebUtility.HtmlDecode(part.Value)); continue; }
            if (part.Groups["shut"].Success) { open.Pop(); continue; }
            string rest = part.Groups["rest"].Value;
            bool isMark = Regex.IsMatch(rest, " data-place(=\"kept\")?$") || part.Groups["name"].Value == "fdv-place", isField = rest.Contains("class=\"field-object\"");
            if (!isPassed && isMark) read.Append('|');
            if (!isPassed && isField) read.Append('f');
            if (part.Groups["name"].Value is "br" or "img" or "wbr" or "input" or "hr" || rest.EndsWith("/", StringComparison.Ordinal)) continue;
            open.Push(isPassed || isMark || isField || rest.Contains("word-picture"));
        }
        return read.ToString().Trim('\n', '\u200B');
    }

    /// <summary>The marks taken out as a view that is not edited does, the HTML is the one drawn without them: line breaks too, at the end, in what is marked and before it, and things that draw nothing.</summary>
    private static void AsWithout(Random random)
    {
        string[] pieces =
        [
            R("<w:t>a</w:t>"), R("<w:t xml:space=\"preserve\"> </w:t>"), "<w:r><w:t>b</w:t></w:r>", R("<w:br/>"), "<w:r><w:br/></w:r>", R("<w:t>c</w:t><w:br/>"), R("<w:tab/>"), R(""), R("<w:pgNum/>"), "<w:r><w:pgNum/></w:r>", InRun['S'].Insert(0, "<w:r>") + "</w:r>",
            "<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>", $"<w:ins w:id=\"6\" w:author=\"A\">{R("")}</w:ins>", $"<w:ins w:id=\"6\" w:author=\"A\">{R("<w:br/>")}</w:ins>", $"<w:ins w:id=\"6\" w:author=\"A\">{R("<w:t>d</w:t><w:br/>")}{R("")}</w:ins>",
            $"<w:sdt><w:sdtPr/><w:sdtContent>{R("<w:t>e</w:t>")}{R("<w:br/>")}<w:ins w:id=\"6\" w:author=\"A\">{R("")}</w:ins></w:sdtContent></w:sdt>", BesideRuns['N'], BesideRuns['f'], BesideRuns['.'], R(InRun['P']), $"<w:hyperlink r:id=\"rId9\">{R("<w:t>g</w:t><w:br/>")}<w:smartTag w:element=\"q\"/></w:hyperlink>",
        ];
        string[] looks = ["", "<w:pPr><w:jc w:val=\"both\"/></w:pPr>", "<w:pPr><w:spacing w:line=\"400\" w:lineRule=\"exact\"/></w:pPr>", "<w:pPr><w:rPr><w:sz w:val=\"48\"/></w:rPr></w:pPr>"];
        string[] blocks = [.. Enumerable.Range(0, 6000).Select(_ => $"<w:p>{looks[random.Next(looks.Length)]}{string.Concat(Enumerable.Range(0, random.Next(1, 7)).Select(_ => pieces[random.Next(pieces.Length)]))}</w:p>")];
        string path = Path.Combine(TestReport.OutputDirectory, "caret-places", "as-without.docx"), note = Xml("aPSb"), header = Xml("aSb");
        string[] Html()
        {
            using DocxWindowedDocument document = Open(path, blocks, note, header);
            return [.. Enumerable.Range(0, blocks.Length).Select(block => document.RenderBlocks(block, 1)[0].Html)];
        }
        string[] marked = Html(), without;
        DocxRangeContent.IsUnmarkedForTest = true;
        try { without = Html(); }
        finally { DocxRangeContent.IsUnmarkedForTest = false; }
        var wrong = Enumerable.Range(0, blocks.Length).Where(block => DocxFidelityTest.WithoutPlaces(marked[block]) != without[block]).ToList();
        int changed = Enumerable.Range(0, blocks.Length).Count(block => marked[block] != without[block]);
        TestReport.Check(wrong.Count == 0 && changed > 3000, $"{changed} of {blocks.Length} paragraphs hold marks; taken out, they are drawn as without ({wrong.Count} are not)"
            + string.Concat(wrong.Take(3).Select(block => $"\n      {blocks[block]}\n      marked  {marked[block]}\n      without {without[block]}")));
    }

    /// <summary>The HTML of a paragraph marks what has a place of its own, and only that: read off it are the places the edits count, at each offset. In a cell, a note and a header the same.</summary>
    private static void Drawn(List<string> paragraphs)
    {
        string path = Path.Combine(TestReport.OutputDirectory, "caret-places", "drawn.docx");
        var random = new Random(28);
        const string Atoms = "abcf(){}[]>.PSHYTGUNCMXDOIV";
        List<string> held = [.. paragraphs.Where(one => one.Length > 0)];
        while (held.Count < 1500)
        {
            string made = string.Concat(Enumerable.Range(0, random.Next(1, 9)).Select(_ => Atoms[random.Next(Atoms.Length)] is var atom && "(){}".IndexOf(atom) >= 0 ? 'a' : atom));
            held.Add(random.Next(3) == 0 ? $"a({made})" : made);
        }
        string note = Xml("aPSb").Replace("</w:pPr>", "</w:pPr><w:r><w:footnoteRef/></w:r>"), header = Xml("aSPHb");
        string[] cells = ["aPNb", "SCa", "IbG"];
        string table = $"<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>{string.Concat(cells.Select(atoms => $"<w:tc>{Xml(atoms)}</w:tc>"))}</w:tr></w:tbl>";
        var wrong = new List<string>();
        using DocxWindowedDocument document = Open(path, [.. held.Select(Xml), table], note, header);
        document.ScanAhead(int.MaxValue);
        static string Expected(string atoms) => string.Concat(atoms.Where(HasPlace).Select(atom => IsThing(atom) ? '|' : atom));
        void Compare(string atoms, string html) { if (ReadOffPage(html) is var read && read != Expected(atoms)) wrong.Add($"{atoms}: {read}, not {Expected(atoms)}: {html}"); }
        for (int block = 0; block < held.Count; block++)
        {
            string html = document.RenderBlocks(block, 1)[0].Html, xml = document.BlockXmlForTest(block);
            Compare(held[block], html);
            string read = ReadOffPage(html);
            for (int at = 0, offset = 0, before = 0; at <= read.Length; at++)
            {
                if (at < read.Length && read[at] == '|') { before++; continue; }
                if (before != DocxRangeContent.PlaceCount(xml, offset)) wrong.Add($"{held[block]} at {offset}: {before} marks, {DocxRangeContent.PlaceCount(xml, offset)} places");
                (offset, before) = (offset + 1, 0);
            }
        }
        AsWithout(random);
        string[] drawnCells = Regex.Matches(document.RenderBlocks(held.Count, 1)[0].Html, "<td.*?</td>", RegexOptions.Singleline).Select(cell => cell.Value).ToArray();
        for (int cell = 0; cell < cells.Length; cell++) Compare(cells[cell], drawnCells[cell]);
        int noted = held.FindIndex(atoms => atoms.Contains('N'));
        Compare("aPSb", Regex.Replace(document.NoteForEditing(noted, 0).Html, "<span class=\"note-mark\">.*?</span>", ""));
        Compare("aSPHb", document.HeaderFooterForEditing(document.Sections[0].Headers.HeaderDefault).Html);
        TestReport.Check(wrong.Count == 0, $"{held.Count} paragraphs drawn, cells, a note and a header: the marks read off the page are the places the edits count ({wrong.Count} are not)" + string.Concat(wrong.Take(6).Select(one => "\n      " + one)));
    }

    /// <summary>Each edit at each place, and each range from one place to another.</summary>
    private static void Everywhere(string held)
    {
        string xml = Xml(held), placed = Placed(held);
        List<(int Offset, int Places)> places = PlacesOf(placed);
        string Edit(int from, int to, string[] lines) => string.Concat(DocxParagraphEditor.ReplaceRange([xml], places[from].Offset, places[to].Offset, lines, places: new DocxRangePlaces(places[from].Places, places[to].Places)));
        for (int from = 0; from < places.Count; from++)
        {
            foreach (string[] lines in Texts)
                Check($"{string.Join("/", lines)} at {from}", held, placed.Insert(from, string.Join("\n", lines)), () => Edit(from, from, lines), held);
            (int offset, int before) = places[from];
            Check($"a note at {from}", held, placed.Insert(from, "N"), () => DocxPlaceMarks.Edited(xml, offset, before, (one, at) => DocxNoteEditor.InsertReference(one, at, WordDocumentNoteKind.Footnote, 9)), held);
            Check($"a table at {from}", held, from == 0 ? "\n" + placed : placed.Insert(from, "\n\n"),
                () => DocxTableEditor.AtPlace(xml, offset, "<w:p></w:p>", false, out _, before), held);
            Check($"in a note at {from}", held, placed.Insert(from, "x\ny"), () =>
                string.Concat(DocxNoteFields.WithRange([xml.Replace("</w:pPr>", "</w:pPr><w:r><w:footnoteRef/></w:r>")], offset, offset, ["x", "y"], new DocxRangePlaces(before, before))), held);
            for (int to = from + 1; to < places.Count; to++)
            {
                string stays = string.Concat(placed.Substring(from, to - from).Where(atom => Kept.IndexOf(atom) >= 0));
                Check($"{from} to {to} deleted", held, placed.Substring(0, from) + stays + placed.Substring(to), () => Edit(from, to, [""]));
                if (stays.Length > 0) continue;
                Check($"{from} to {to} typed over", held, placed.Substring(0, from) + "x" + placed.Substring(to), () => Edit(from, to, ["x"]));
                Check($"{from} to {to} pasted over", held, placed.Substring(0, from) + "x\ny" + placed.Substring(to), () => Edit(from, to, ["x", "y"]));
            }
            // from there to a place of another paragraph
            foreach (string next in new[] { "cSNd", "PCd" })
            {
                List<(int Offset, int Places)> ends = PlacesOf(Placed(next));
                for (int to = 0; to < ends.Count; to++)
                {
                    int end = to;
                    if (placed.Substring(from).Any(atom => Kept.IndexOf(atom) >= 0)) continue;
                    foreach (string[] lines in new string[][] { [""], ["x"], ["x", "y"] })
                        Check($"{from} to {to} of {next} becomes {string.Join("/", lines)}", held, placed.Substring(0, from) + string.Join("\n", lines) + Placed(next).Substring(to), () =>
                            string.Concat(DocxParagraphEditor.ReplaceRange([xml, Xml(next)], offset, ends[end].Offset, lines, places: new DocxRangePlaces(before, ends[end].Places))));
                }
            }
        }
    }

    /// <summary>Where nothing of the kind stands, a told count changes nothing: byte for byte what plain typing, Enter and a deletion make.</summary>
    private static void Plain()
    {
        int others = 0;
        foreach (string held in new[] { "", "abc", "{ab}c", "a(bc)d", "a[b]c", "afb", "a.b" })
        {
            string xml = Xml(held);
            int length = Placed(held).Length;
            for (int from = 0; from <= length; from++)
                for (int to = from; to <= length; to++)
                    foreach (string[] lines in to == from ? Texts : [[""], ["x"], ["x", "y"]])
                        if (!DocxParagraphEditor.ReplaceRange([xml], from, to, lines).SequenceEqual(DocxParagraphEditor.ReplaceRange([xml], from, to, lines, places: new DocxRangePlaces(0, 0)))) others++;
        }
        string big = $"<w:p>{R("<w:t>" + new string('a', 200_000) + "</w:t>")}</w:p>";
        double Time(DocxRangePlaces places)
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            for (int i = 0; i < 40; i++) DocxParagraphEditor.ReplaceRange([big], 100_000, 100_000, ["x"], places: places);
            return watch.Elapsed.TotalMilliseconds / 40;
        }
        Time(default); Time(new(0, 0));
        TestReport.Check(others == 0, $"with nothing there a told count changes nothing ({others}); a letter in a paragraph of 200,000: {Time(default):0.00} ms, told {Time(new(0, 0)):0.00} ms");
    }

    /// <summary>Text with a look of its own, typed or pasted rich between two things, Enter with a look: the things beside it keep theirs.</summary>
    private static void Looks()
    {
        var look = new DocxRunFormat(Italic: true, Color: "FF0000");
        string path = Path.Combine(TestReport.OutputDirectory, "caret-places", "looks.docx");
        var wrong = new List<string>();
        foreach (char one in Things)
            foreach (string held in new[] { $"a{one}{one}b", $"{one}{one}", $"a{one}{one}" })
            {
                using DocxWindowedDocument document = Open(path, [Xml(held), Xml("ab")], Xml("a"), Xml("a"));
                int offset = held[0] == 'a' ? 1 : 0;
                string thing = InRun.TryGetValue(one, out string? inRun) ? R(inRun) : BesideRuns[one];
                foreach ((string what, DocxParagraphEdit edit, string made) in new (string, DocxParagraphEdit, string)[]
                {
                    ("typed", new DocxParagraphReplaceText(offset, 0, "x") { Format = look, PlacesBefore = 1 }, "x"),
                    ("pasted", new DocxParagraphReplaceRangeFormatted(offset, 0, offset, [new DocxPastedParagraph([new DocxPastedRun("x", look)])]) { PlacesBefore = 1 }, "x"),
                    ("two lines pasted", new DocxParagraphReplaceRangeFormatted(offset, 0, offset, [new DocxPastedParagraph([new DocxPastedRun("x", look)]), new DocxPastedParagraph([new DocxPastedRun("y", look)])]) { PlacesBefore = 1 }, "x\ny"),
                    ("Enter", new DocxParagraphEnter(offset, look) { PlacesBefore = 1 }, "\n"),
                })
                {
                    document.ApplyParagraphEdit(0, edit);
                    string xml = document.BlockXmlForTest(0) + (made.Contains('\n') ? document.BlockXmlForTest(1) : ""), content = Regex.Replace(xml, "<w:pPr>.*?</w:pPr>", "");
                    int kept = content.Split(thing).Length - 1;
                    bool isLooked = made == "\n" || Regex.IsMatch(content, "<w:i ?/>.*<w:t[^>]*>x</w:t>");
                    if (Placed(Letters(xml)) != Placed(held).Insert(offset + 1, made) || kept != 2 || !isLooked) wrong.Add($"{what} in {held}: {kept} kept: {content}");
                    document.Undo();
                }
            }
        foreach (string one in wrong.Take(8)) TestReport.Check(false, one);
        TestReport.Check(wrong.Count == 0, $"text with a look of its own leaves the look of what stands beside it ({wrong.Count} do not)");
    }

    /// <summary>What Backspace and Delete find: a thing that goes, one that stays, nothing.</summary>
    private static void Beside()
    {
        string Of(string held) => string.Concat(PlacesOf(Placed(held)).Select(place => string.Concat(new[] { true, false }.Select(backward => In(held, place, backward, _ => true) switch
            { DocxThingBeside.Deleted => "d", DocxThingBeside.Kept => "k", DocxThingBeside.Control => "c", _ => "-" })) + " "));
        static DocxThingBeside In(string held, (int Offset, int Places) place, bool backward, Func<string, bool> isDrawn) => DocxRangeContent.Beside(Xml(held), place.Offset, ref place.Places, backward, isDrawn);
        TestReport.Check(Of("aPNb") == "-- -d dd d- -- " && Of("aCIb") == "-- -c ck k- -- " && Of("fOb") == "-- -d d- -- ", $"beside each place, before and behind: {Of("aPNb")}| {Of("aCIb")}| {Of("fOb")}");
        string path = Path.Combine(TestReport.OutputDirectory, "caret-places", "beside.docx");
        // two that draw nothing: an empty control, and one of hidden text; what is drawn stands behind them
        const string Unseen = "<w:sdt><w:sdtContent/></w:sdt><w:smartTag w:element=\"q\"><w:r><w:rPr><w:vanish/></w:rPr><w:t>q</w:t></w:r></w:smartTag>";
        // (a picture in a hidden run too)
        const string UnseenPicture = "<w:r><w:rPr><w:vanish/></w:rPr><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r>";
        string WithUnseen(string atoms) => Xml(atoms).Replace(BesideRuns['.'], Unseen);
        using DocxWindowedDocument document = Open(path, [Xml("aSNb"), $"<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc>{Xml("aS")}</w:tc><w:tc>{Xml("SCa")}</w:tc></w:tr></w:tbl>", WithUnseen("a.b"), WithUnseen("a.Nb"), WithUnseen("aC.b"), Xml("a.b").Replace(BesideRuns['.'], UnseenPicture)], Xml("q"), Xml("q"));
        int[] counts = [document.ThingsAt(0, 0), document.ThingsAt(0, 1), document.ThingsAt(0, 2), document.ThingsAt(1, 1), document.ThingsAt(1, 2), document.ThingsAt(1, 3), document.ThingsAt(2, 1)];
        string Asked(int block, int offset, int places, bool backward) => $"{document.ThingBeside(block, offset, ref places, backward)} {places}";
        string[] beside = [Asked(0, 1, 2, true), Asked(1, 1, 0, false), Asked(1, 2, 2, true), Asked(1, 2, 0, true)];
        TestReport.Check(counts.SequenceEqual([0, 2, 0, 1, 2, 0, 2]) && beside.SequenceEqual(["Deleted 2", "Deleted 0", "Control 2", "Nothing 0"]),
            $"asked of a document, a cell too: {string.Join(" ", counts)}; {string.Join(", ", beside)}");
        string[] over = [Asked(2, 1, 0, false), Asked(2, 1, 2, true), Asked(2, 1, 1, false), Asked(3, 1, 0, false), Asked(3, 1, 2, true), Asked(3, 1, 3, true), Asked(4, 1, 3, true), Asked(4, 1, 1, false), Asked(4, 1, 0, false), Asked(5, 1, 0, false), Asked(5, 1, 1, true)];
        TestReport.Check(over.SequenceEqual(["Nothing 2", "Nothing 0", "Nothing 2", "Deleted 2", "Nothing 0", "Deleted 3", "Control 1", "Nothing 3", "Control 0", "Nothing 1", "Nothing 0"]), $"what draws nothing is gone over: {string.Join(", ", over)}");
        SeenWithoutLetters();
    }

    /// <summary>What is seen without a letter in it is there for a key: a box with an empty paragraph, a line, a control that holds a break alone. Each asked of is drawn by itself, whatever else the paragraph holds.</summary>
    private static void SeenWithoutLetters()
    {
        const string Drawing = "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"";
        static string Shape(string preset, string box) => $"<w:r><w:drawing><wp:inline {Drawing}><wp:extent cx=\"914400\" cy=\"457200\"/><wp:docPr id=\"7\" name=\"q\"/><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/>"
            + $"<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln></wps:spPr>{box}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        const string Control = "<w:sdt><w:sdtContent><w:r><w:br w:type=\"BREAK\"/></w:r></w:sdtContent></w:sdt>", EmptyBox = "<wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx>";
        string[] things = [Shape("rect", EmptyBox), Shape("line", ""), Control.Replace("BREAK", "page"), Control.Replace("BREAK", "column"),
            "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:72pt;height:36pt\"><v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r>",
            "<w:sdt><w:sdtContent><w:bookmarkStart w:id=\"5\" w:name=\"q\"/><w:bookmarkEnd w:id=\"5\"/></w:sdtContent></w:sdt>", "<w:sdt><w:sdtContent><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr></w:r></w:sdtContent></w:sdt>",
            "<w:ins w:id=\"9\" w:author=\"q\"><w:r><w:rPr><w:vanish/></w:rPr><w:br w:type=\"page\"/></w:r></w:ins>"];
        string[] expected = ["Deleted", "Deleted", "Control", "Control", "Deleted", "Nothing", "Nothing", "Nothing"];
        string With(string thing) => Xml("aSb").Replace(R(InRun['S']), thing);
        const int Many = 2000;
        string path = Path.Combine(TestReport.OutputDirectory, "caret-places", "seen.docx");
        using DocxWindowedDocument document = Open(path, [.. things.Select(With), $"<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>{string.Concat(things.Select(thing => $"<w:tr><w:tc>{With(thing)}</w:tc></w:tr>"))}</w:tbl>",
            $"<w:p>{string.Concat(Enumerable.Repeat(BesideRuns['N'], Many))}<w:r><w:t>b</w:t></w:r></w:p>"], Xml("a"), Xml("a"));
        string Asked(int block, int offset, int places, bool backward) => document.ThingBeside(block, offset, ref places, backward).ToString();
        // (a cell's "ab", then its mark)
        foreach ((string where, int block, int offset) in things.Select((_, i) => ("", i, 1)).Concat(things.Select((_, i) => (" in a cell", things.Length, 3 * i + 1))))
        {
            int thing = where.Length == 0 ? block : offset / 3;
            string found = $"{Asked(block, offset, 0, false)} {Asked(block, offset, 1, true)}";
            TestReport.Check(found == $"{expected[thing]} {expected[thing]}", $"beside thing {thing}{where}, behind and before: {found}");
        }
        int before = document.ThingsDrawnForTest;
        string last = Asked(things.Length + 1, 0, Many, true), middle = Asked(things.Length + 1, 0, Many / 2, false);
        TestReport.Check(last == "Deleted" && middle == "Deleted" && document.ThingsDrawnForTest - before == 2, $"beside {Many} notes: {last}, {middle}, {document.ThingsDrawnForTest - before} drawn for two keys");
    }

    private static DocxWindowedDocument Open(string path, string[] blocks, string note, string header)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.Delete(path);
        const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Types = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            void Entry(string entry, string text) { using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false)); writer.Write(text); }
            string Type(string part, string type) => $"<Override PartName=\"/word/{part}.xml\" ContentType=\"{Types}{type}+xml\"/>";
            Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + Type("document", "document.main") + Type("footnotes", "footnotes") + Type("header1", "header") + "</Types>");
            Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/footnotes\" Target=\"footnotes.xml\"/><Relationship Id=\"rId2\" Type=\"{Office}/header\" Target=\"header1.xml\"/><Relationship Id=\"rId9\" Type=\"{Office}/hyperlink\" Target=\"http://a.example/\" TargetMode=\"External\"/></Relationships>");
            Entry("word/footnotes.xml", $"<w:footnotes {W}><w:footnote w:id=\"1\">{note}</w:footnote></w:footnotes>");
            Entry("word/header1.xml", $"<w:hdr {W}>{header}</w:hdr>");
            Entry("word/document.xml", $"<w:document {W}><w:body>{string.Concat(blocks)}<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId2\"/></w:sectPr></w:body></w:document>");
        }
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    /// <summary>Random edits at told places in paragraphs, cells, a note and a header: as the walk, the index as a fresh scan's, all undone and redone, the journal replayed.</summary>
    private static void InDocument(bool big)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "caret-places"), path = Path.Combine(folder, $"places-{big}.docx"), journals = Path.Combine(folder, $"journals-{big}");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string[] texts = ["aPNb", "", "aCSb", "NaP", "aIHb", "aSN"];
        string Cell(string atoms) => $"<w:tc>{Xml(atoms)}</w:tc>";
        string note = Xml("aPSb").Replace("</w:pPr>", "</w:pPr><w:r><w:footnoteRef/></w:r>"), header = Xml("aSPb");
        string[] blocks = [.. texts.Select(Xml), $"<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>{Cell("aPNb")}{Cell("SCa")}</w:tr></w:tbl>", Xml("aPb"), .. big ? Enumerable.Repeat(Xml("ab"), 4000) : []];
        var random = new Random(20261228);
        string[] first, last;
        int steps = 0, wrong = 0, told = 0;
        using (DocxWindowedDocument document = Open(path, blocks, note, header))
        {
            string All(int block) => document.BlockXmlForTest(block);
            string[] Blocks() => [.. Enumerable.Range(0, Math.Min(document.BlockCount, 60)).Select(All), All(document.BlockCount - 2)];
            document.AttachJournal(journals);
            first = Blocks();
            string Whole() => string.Join("\n", Enumerable.Range(0, Math.Min(document.BlockCount, 12)).Select(block => Placed(Letters(All(block)))));
            for (int round = 0; round < 160; round++)
            {
                int block = random.Next(Math.Min(document.BlockCount - 1, 12));
                bool isTable = All(block).StartsWith("<w:tbl", StringComparison.Ordinal);
                string held = Placed(Letters(All(block)));
                List<(int Offset, int Places)> places = PlacesOf(held);
                int from = random.Next(places.Count), to = random.Next(3) > 0 ? from : random.Next(from, places.Count);
                if (held.Substring(from, to - from).Any(atom => atom is 'I' or 'V' or '\n')) to = from;
                string[] lines = to > from && random.Next(2) == 0 ? [""] : Texts[random.Next(Texts.Length)];
                var sides = (PlacesBefore: places[from].Places, EndPlacesBefore: places[to].Places);
                (int start, int end) = (places[from].Offset, places[to].Offset);
                DocxParagraphEdit edit = lines.Length == 1
                    ? new DocxParagraphReplaceText(start, end - start, lines[0]) { PlacesBefore = sides.PlacesBefore, EndPlacesBefore = sides.EndPlacesBefore }
                    : from == to && lines is ["", ""] && random.Next(2) == 0 ? new DocxParagraphEnter(start, new DocxRunFormat(Italic: true)) { PlacesBefore = sides.PlacesBefore }
                    : new DocxParagraphReplaceRange(start, block, end, lines) { PlacesBefore = sides.PlacesBefore, EndPlacesBefore = sides.EndPlacesBefore };
                string expected = held.Substring(0, from) + string.Join("\n", lines) + held.Substring(to), before = Whole();
                document.ApplyParagraphEdit(block, edit);
                DocxCaret caret = default;
                steps++;
                string made = isTable ? Placed(Letters(All(block))) : string.Join("\n", Enumerable.Range(block, lines.Length).Select(at => Placed(Letters(All(at)))));
                bool isRight = made == expected && document.LiveIndexMatchesFreshScan(out _), isBack = true;
                if (random.Next(2) == 0)
                {
                    // (as many more after it as it added)
                    string[] Some(int more) => [.. Enumerable.Range(0, Math.Min(document.BlockCount, 12 + more)).Select(at => Placed(Letters(All(at))))];
                    string[] with = Some(isTable ? 0 : lines.Length - 1);
                    document.Undo(out DocxUndoneChange? undone);
                    isBack = Whole() == before && undone!.Caret == new DocxCaret(block, end, sides.EndPlacesBefore);
                    isBack &= Tells(undone!.Text, with, Some(0));
                    string[] without = Some(0);
                    document.Redo(out DocxUndoneChange? redone);
                    // past all that was put in
                    (int line, string tail) = (block + (isTable ? 0 : lines.Length - 1), held.Substring(to));
                    caret = redone!.Caret;
                    isBack &= Tells(redone.Text, without, Some(isTable ? 0 : lines.Length - 1));
                    told += 2;
                    string now = Placed(Letters(All(line)));
                    isBack &= caret.Block == line && PlacesOf(now).IndexOf((caret.Offset, caret.PlacesBefore ?? -1)) == now.Length - tail.Length;
                }
                if (isRight && isBack) continue;
                if (++wrong > 4) break;
                TestReport.Check(false, $"{edit} of {held.Replace("\n", "/")} in block {block}: {made.Replace("\n", "/")}, not {expected.Replace("\n", "/")}; undone and redone {isBack} ({caret})");
            }
            // a note and a header
            int noted = Enumerable.Range(0, document.BlockCount).First(block => All(block).Contains("footnoteReference w:id=\"1\"", StringComparison.Ordinal));
            document.ApplyParagraphEdit(noted, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(1, 0, 1, ["x"]) { PlacesBefore = 1, EndPlacesBefore = 1 }), new DocxNoteStep(0, new DocxParagraphReplaceRange(1, 0, 1, [""]) { PlacesBefore = 0, EndPlacesBefore = 1 }) { IsOfOneThing = true }]));
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter("word/header1.xml", [new DocxNoteStep(0, new DocxParagraphReplaceRange(1, 0, 1, ["x", "y"]) { PlacesBefore = 1, EndPlacesBefore = 1 })]));
            string headerNow = Placed(Letters(document.PartTextForTest("word/header1.xml")!));
            TestReport.Check(headerNow == "aSx\nyPb", $"in a header: {headerNow.Replace("\n", "/")}");
            // one press where no such thing stands beside the caret: refused, nothing made
            bool isRefused = false;
            try { document.ApplyParagraphEdit(noted, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(1, 0, 1, [""]) { PlacesBefore = 5, EndPlacesBefore = 6 }) { IsOfOneThing = true }])); }
            catch (DocxEditRefusedException) { isRefused = true; }
            TestReport.Check(isRefused, "one press in a note beside nothing: refused");
            last = Blocks();
            while (document.CanUndo) document.Undo();
            bool isFirst = Blocks().SequenceEqual(first);
            while (document.CanRedo) document.Redo();
            TestReport.Check(wrong == 0 && isFirst && Blocks().SequenceEqual(last), $"{steps} edits at told places in a document of {blocks.Length} blocks; all undone: as it was {isFirst}; redone: as made; {told} undos and redos told the text and the things they changed");
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, InMemory);
        recovered.ScanAhead(int.MaxValue);
        recovered.AttachJournal(journals);
        string[] replayed = [.. Enumerable.Range(0, Math.Min(recovered.BlockCount, 60)).Select(recovered.BlockXmlForTest), recovered.BlockXmlForTest(recovered.BlockCount - 2)];
        TestReport.Check(replayed.SequenceEqual(last), "the journal replayed: the same");
        recovered.SaveEdits();
        recovered.Dispose();
        using ZipArchive saved = ZipFile.OpenRead(path);
        string Part(string name) { using var reader = new StreamReader(saved.GetEntry(name)!.Open()); return Placed(Letters(reader.ReadToEnd().Replace(" />", "/>"))); }
        TestReport.Check(Part("word/footnotes.xml") == "axSb" && Part("word/header1.xml") == "aSx\nyPb", $"in the saved note and header: {Part("word/footnotes.xml")}, {Part("word/header1.xml").Replace("\n", "/")}");
    }

    /// <summary>
    /// Whether what an undo or a redo told makes <paramref name="after"/> of <paramref name="before"/> (blocks from the document's first on), the things in it too: what is before, between and after the changes told is as it
    /// was, and each put in the letters, the paragraphs and at its end the things it says.
    /// </summary>
    private static bool Tells(DocxStepText step, string[] before, string[] after)
    {
        if (!step.IsKnown) return false;
        string was = string.Join("\n", before), now = string.Join("\n", after);
        if (step.Changes is not { } changes) return was == now;
        List<(int Offset, int Places)> places = PlacesOf(was);
        int Start(int block) => before.Take(block).Sum(one => one.Count(atom => !IsThing(atom)) + 1);
        string Letters(string text) => string.Concat(text.Select(letter => $"[{Things}]*{(letter < ' ' ? "\n" : letter.ToString())}"));
        var expected = new StringBuilder("^");
        int at = 0;
        foreach (DocxChangedText change in changes)
        {
            int from = places.IndexOf((Start(change.Block) + change.Offset, change.PlacesBefore)), to = places.IndexOf((Start(change.EndBlock) + change.EndOffset, change.EndPlacesBefore));
            if (from < at || to < from) return false;
            expected.Append(was, at, from - at).Append(Letters(change.Put));
            if (change.Lines > 1) expected.Append($"[{Things}]*\n(?:[^\n]*\n){{{change.Lines - 2}}}{Letters(change.PutLast!)}");
            expected.Append($"[{Things}]{{{change.Things}}}");
            at = to;
        }
        return Regex.IsMatch(now, expected.Append(was, at, was.Length - at).Append("$(?!\n)").ToString());
    }

    /// <summary>
    /// What is told of an undo and a redo, wherever the change was: random edits at places among things, in paragraphs, over several of them, in and over the cells of a table (paragraphs added to a cell and taken from it
    /// too). Each is told in whole, a change for each cell it changed; the paragraphs read for it do not grow with what was put in.
    /// </summary>
    private static void Told()
    {
        string path = Path.Combine(TestReport.OutputDirectory, "caret-places", "told.docx");
        static string Cell(params string[] atoms) => $"<w:tc>{string.Concat(atoms.Select(Xml))}</w:tc>";
        string table = "<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>" + $"<w:tr>{Cell("aPb")}{Cell("P")}</w:tr><w:tr>{Cell("ab", "NPa")}{Cell("SS")}</w:tr><w:tr>{Cell("")}{Cell("aS", "P", "b")}</w:tr></w:tbl>";
        string[] blocks = [Xml("aP"), Xml("Pa"), Xml(""), Xml("aSNb"), table, Xml("P"), Xml("P"), Xml("ab"), Xml("ab")];
        var random = new Random(20261229);
        int told = 0, over = 0, cells = 0, wrong = 0, refused = 0;
        using (DocxWindowedDocument document = Open(path, blocks, Xml("a"), Xml("a")))
        {
            string All(int block) => document.BlockXmlForTest(block);
            string[] Now() => [.. Enumerable.Range(0, document.BlockCount - 1).Select(block => Placed(Letters(All(block))))];
            bool IsTable(int block) => All(block).StartsWith("<w:tbl", StringComparison.Ordinal);
            for (int round = 0; round < 1500 && wrong < 5; round++)
            {
                string[] before = Now();
                int block = random.Next(before.Length), end = IsTable(block) ? block : Math.Min(before.Length - 1, block + random.Next(3));
                for (int at = block; at <= end; at++) if (end > block && IsTable(at)) end = block;
                List<(int Offset, int Places)> starts = PlacesOf(before[block]), ends = PlacesOf(before[end]);
                int from = random.Next(starts.Count), to = random.Next(end == block ? from : 0, ends.Count);
                if (random.Next(3) == 0 && end == block) to = from;
                string[] lines = before.Length > 14 || random.Next(2) == 0 ? [""] : new string[][] { ["a"], ["", ""], ["a", ""], ["ab", "c", "a"], ["", "", ""] }[random.Next(5)];
                if (from == to && end == block && lines is [""]) continue;
                try { document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(starts[from].Offset, end, ends[to].Offset, lines) { PlacesBefore = starts[from].Places, EndPlacesBefore = ends[to].Places }); }
                catch (DocxEditRefusedException) { refused++; continue; }
                string[] after = Now();
                if (after.SequenceEqual(before)) continue;
                document.Undo(out DocxUndoneChange? undone);
                bool isBack = Now().SequenceEqual(before);
                document.Redo(out DocxUndoneChange? redone);
                bool isRight = isBack && Tells(undone!.Text, after, before) && Tells(redone!.Text, before, after);
                told += 2;
                if (end > block || lines.Length > 1) over++;
                if (undone!.Text.Changes is { Length: > 1 }) cells++;
                if (isRight) continue;
                wrong++;
                static string Say(DocxUndoneChange? made) => made!.Text.Changes is { } all ? string.Join(", ", all) : made.Text.IsKnown ? "nothing" : "not known";
                TestReport.Check(false, $"[{string.Join("|", before)}] block {block} place {from} to block {end} place {to}, {lines.Length} lines: [{string.Join("|", after)}]; undone: {Say(undone)}; redone: {Say(redone)}".Replace("\n", "/"));
            }
        }
        TestReport.Check(wrong == 0 && over > 500 && cells > 20, $"{told} undos and redos told what they did to the text, {over} edits of them over paragraphs, {cells} over cells ({refused} refused)");

        // looks alone: no text and nothing that stands in it is another, over what holds things too
        using (DocxWindowedDocument document = Open(Path.Combine(TestReport.OutputDirectory, "caret-places", "told-looks.docx"), [.. blocks, Xml("aCNTNPb")], Xml("a"), Xml("a")))
        {
            string[] Now() => [.. Enumerable.Range(0, document.BlockCount - 1).Select(block => Placed(Letters(document.BlockXmlForTest(block))))];
            string[] held = Now();
            int looks = 0, notTold = 0;
            foreach ((int block, int offset, int end, int endOffset) in new[] { (0, 0, 0, 1), (1, 0, 1, 1), (3, 0, 3, 2), (3, 1, 3, 1), (5, 0, 5, 0), (0, 1, 1, 1), (0, 0, 3, 1), (4, 0, 4, 2), (3, 0, 5, 0), (9, 0, 9, 2), (9, 1, 9, 1), (8, 0, 9, 1) })
                foreach (DocxParagraphEdit edit in new DocxParagraphEdit[] {
                    new DocxParagraphFormatRange(offset, end, endOffset, new DocxRunFormat(Bold: true)), new DocxParagraphFormatRange(offset, end, endOffset, new DocxRunFormat(Italic: true), ResetParagraphs: true),
                    new DocxParagraphSetFormat(end, new DocxParagraphFormat { Alignment = "center" }, offset, endOffset) })
                {
                    string xml = string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest));
                    document.ApplyParagraphEdit(block, edit);
                    if (string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest)) == xml) continue;
                    document.Undo(out DocxUndoneChange? undone);
                    document.Redo(out DocxUndoneChange? redone);
                    looks += 2;
                    foreach (DocxUndoneChange? step in new[] { undone, redone })
                        if (!(step!.Text is { IsKnown: true, Changes: null })) { notTold++; TestReport.Check(false, $"{edit} of block {block}, {held[block].Replace("\n", "/")}: {(step.Text.IsKnown ? string.Join(", ", step.Text.Changes!) : "not known")}"); }
                    document.Undo();
                }
            // the selection comes back on its own sides, undone and made again: |P S N| of "aSNb" and the like
            foreach (DocxParagraphEdit edit in new DocxParagraphEdit[] {
                new DocxParagraphFormatRange(0, 9, 1, new DocxRunFormat(Bold: true)), new DocxParagraphSetFormat(9, new DocxParagraphFormat { Alignment = "center" }, 1, 1) })
                foreach (bool pointIsStart in new[] { false, true })
                {
                    int from = edit is DocxParagraphFormatRange { Offset: 0 } ? 0 : 1;
                    int? before = from == 0 ? null : 1;
                    document.ApplyParagraphEdit(9, edit with { PlacesBefore = before, EndPlacesBefore = 4, OfSelection = true, PointIsStart = pointIsStart });
                    document.Undo(out DocxUndoneChange? undone);
                    document.Redo(out DocxUndoneChange? redone);
                    (DocxCaret start, DocxCaret stop) = (new(9, from, before), new(9, 1, 4));
                    foreach (DocxUndoneChange? step in new[] { undone, redone })
                        TestReport.Check(pointIsStart ? step!.Caret == start && step.SelectedFrom == stop : step!.Caret == stop && step.SelectedFrom == start,
                            $"{edit.GetType().Name} from {start}{(pointIsStart ? ", selected backward" : "")}: {step.SelectedFrom} to {step.Caret}");
                    document.Undo();
                }
            TestReport.Check(looks > 30 && notTold == 0 && Now().SequenceEqual(held), $"{looks} undos and redos of formats beside and over things told that no text is another");
        }

        // read at the two ends alone
        int read = 0;
        string[] many = [.. Enumerable.Repeat(Xml("a"), 20000)];
        string Read(string[] from, int at) { read++; return from[at]; }
        string[] few = [Xml("aP"), Xml("Pb")], long_ = [Xml("aP"), .. many, Xml("Pb")];
        DocxStepText put = DocxStepText.OfParagraphs(7, 2, at => Read(few, at), long_.Length, at => Read(long_, at), new DocxCaret(7 + 20000, 1, 0));
        TestReport.Check(put.Changes is [{ Block: 7, Offset: 1, EndBlock: 7, EndOffset: 1, PlacesBefore: 1, EndPlacesBefore: 1, Lines: 20001 }] && read <= 8, $"20,000 paragraphs put between two: {put.Changes?[0]}, {read} paragraphs read");
    }

    /// <summary>Backspace takes a variation selector with its letter, Delete the letter alone (delete.cxx SwWrtShell::DelLeft, DelRight).</summary>
    private static void Letter()
    {
        string path = Path.Combine(TestReport.OutputDirectory, "caret-places", "letters.docx");
        static string T(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
        using DocxWindowedDocument document = Open(path, [T("a\u2665\uFE0Fb"), T("\U0001F600\uFE0E"), T("\u4E08\U000E0100"), T("\uFE0F"), T("ab")], T("n"), T("h"));
        int[] lengths = [document.CharacterLengthBeside(0, 3, true), document.CharacterLengthBeside(1, 3, true), document.CharacterLengthBeside(2, 3, true), document.CharacterLengthBeside(3, 1, true),
            document.CharacterLengthBeside(4, 1, true), document.CharacterLengthBeside(0, 1, false), document.CharacterLengthBeside(1, 0, false)];
        TestReport.Check(lengths.SequenceEqual([2, 3, 3, 1, 1, 1, 2]), $"a variation selector goes with its letter: {string.Join(" ", lengths)}");
    }
}
