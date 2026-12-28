using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A delete over many paragraphs: what stays of those between its ends (marks, no emptied runs), that they are not edited one by one, that the index
/// follows without a scan and its records come back with the undo - and, over random deletes, list edits, undos and redos, that the index is what a
/// fresh scan of the body finds.
/// </summary>
public static class DocxRangeDeleteTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    public static void Run(int edits = 400, int seed = 20261224)
    {
        TestReport.Step("Docx delete over many paragraphs");
        string folder = Path.Combine(TestReport.OutputDirectory, "range-delete");
        Directory.CreateDirectory(folder);
        WhatStays(folder);
        LikeOneByOne();
        Objects();
        ObjectsInDocument(folder);
        RandomObjects(seed);
        PlaceNamed();
        LongParagraphs(folder);
        AfterEmptyParagraph(folder);
        BetweenTheEnds(folder);
        MarksInOrder(folder, seed);
        Local(folder);
        LetGo(folder);
        Random(folder, edits, seed);
    }

    private static DocxWindowedDocument Open(string folder, string name, string body, string? styles = null)
    {
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            void Entry(string entry, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
            if (styles is not null)
            {
                Entry("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/styles\" Target=\"styles.xml\"/></Relationships>");
                Entry("word/styles.xml", $"<w:styles {W}>{styles}</w:styles>");
            }
        }
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Deleted(DocxWindowedDocument document, int block, int offset, int endBlock, int endOffset)
    {
        document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(offset, endBlock, endOffset, [""]));
        return document.BlockXmlForTest(block);
    }

    private static string P(string content) => $"<w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr>{content}</w:p>";
    private static string R(string text) => $"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    /// <summary>The marks of the paragraphs between whose other ends are outside, and comments', stay in order; runs, properties and whole bookmarks go (LibreOffice, SwUndoDelete: the nodes between are moved out whole).</summary>
    private static void WhatStays(string folder)
    {
        string between = P("<w:proofErr w:type=\"spellStart\"/>" + R("one ") + "<w:r><w:tab/><w:t>two</w:t><w:br/></w:r><w:proofErr w:type=\"spellEnd\"/>")
                         + P("<w:bookmarkStart w:id=\"1\" w:name=\"a&gt;b\"/>" + R("three") + "<w:commentRangeStart w:id=\"2\"/>") + "<w:p/>"
                         + P(R("four") + "<w:commentRangeEnd w:id=\"2\"/><w:permStart w:id=\"3\" w:edGrp=\"everyone\"/><w:bookmarkEnd w:id=\"8\"/>") + P("<w:permEnd w:id=\"3\"/><w:bookmarkEnd w:id=\"1\"/><w:bookmarkStart w:id=\"9\" w:name=\"c\"/>" + R("five"));
        long edited = DocxTakenOutParagraphs.EditedForTest;
        using DocxWindowedDocument document = Open(folder, "stays.docx", P(R("first")) + between + P(R("last")) + P(R("after")));
        string joined = Deleted(document, 0, 2, 6, 2);
        const string Marks = "<w:commentRangeStart w:id=\"2\"/><w:commentRangeEnd w:id=\"2\"/><w:bookmarkEnd w:id=\"8\"/><w:bookmarkStart w:id=\"9\" w:name=\"c\"/>";
        TestReport.Check(joined == P(R("fi") + Marks + R("st")), $"the marks with an end outside stay, no emptied run, spelling mark nor whole bookmark does: {joined}");
        TestReport.Check(DocxTakenOutParagraphs.EditedForTest == edited, $"none of the paragraphs between is edited ({DocxTakenOutParagraphs.EditedForTest - edited})");
        document.Undo();
        TestReport.Check(document.BlockCount == 9 && document.BlockXmlForTest(2).Contains("three", StringComparison.Ordinal), "undone");

        edited = DocxTakenOutParagraphs.EditedForTest;
        using DocxWindowedDocument picture = Open(folder, "stays-picture.docx", P(R("first")) + P("<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>") + P(R("x") + "<w:r><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r>") + P(R("y") + "<w:bookmarkEnd w:id=\"1\"/>") + P(R("last")));
        joined = Deleted(picture, 0, 2, 4, 2);
        TestReport.Check(joined == P(R("fi") + R("st")) && DocxTakenOutParagraphs.EditedForTest == edited,
                         $"a paragraph with a symbol is passed too, the symbol and the bookmark around it go ({DocxTakenOutParagraphs.EditedForTest - edited}): {joined}");
    }

    private const string Picture = "<w:r><w:drawing><wp:inline><wp:docPr id=\"1\"/><w:bookmarkStart w:id=\"70\" w:name=\"in\"/><w:bookmarkEnd w:id=\"70\"/></wp:inline></w:drawing></w:r>",
        Floating = "<w:r><w:drawing><wp:anchor><wp:docPr id=\"2\"/></wp:anchor></w:drawing></w:r>", Symbol = "<w:r><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r>",
        Note = "<w:r><w:footnoteReference w:id=\"2\"/></w:r>", CommentStart = "<w:commentRangeStart w:id=\"5\"/>", CommentEnd = "<w:commentRangeEnd w:id=\"5\"/>";
    private static string Control(string content) => $"<w:sdt><w:sdtPr><w:lock w:val=\"sdtContentLocked\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";
    private static string Start(int id, string name = "m") => $"<w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/>";
    private static string End(int id) => $"<w:bookmarkEnd w:id=\"{id}\"/>";

    /// <summary>What a deletion takes beside text, case by case, as LibreOffice (<see cref="DocxRangeContent"/>).</summary>
    private static void Objects()
    {
        const string Cut = "cut";       // what is left is "one|two" with nothing between
        const string Emptied = "<w:r><w:rPr><w:b/></w:rPr></w:r>";       // a run whose text all went
        (string Name, string[] Paragraphs, int From, int To, int? StartPlaces, int? EndPlaces, string Left)[] cases =
        [
            ("a picture inside", [R("one") + Picture + R("two")], 2, 4, null, null, R("on") + R("wo")),
            ("a picture at the start of the range", [R("one") + Picture + R("two")], 3, 4, null, null, R("one") + Picture + R("wo")),
            ("the same, told to be in it", [R("one") + Picture + R("two")], 3, 4, 0, null, R("one") + R("wo")),
            ("a picture at the end of the range", [R("one") + Picture + R("two")], 2, 3, null, null, R("on") + Picture + R("two")),
            ("the same, told to be in it", [R("one") + Picture + R("two")], 2, 3, null, 1, R("on") + R("two")),
            ("a picture alone", [R("one") + Picture + Symbol + R("two")], 3, 3, 0, 1, R("one") + Symbol + R("two")),
            ("the symbol after it", [R("one") + Picture + Symbol + R("two")], 3, 3, 1, 2, R("one") + Picture + R("two")),
            ("nothing", [R("one") + Picture + R("two")], 3, 3, null, null, R("one") + Picture + R("two")),
            ("an anchored picture has no place of its own", [R("one") + Floating + Symbol + R("two")], 3, 3, 0, 1, R("one") + Floating + R("two")),
            ("an anchored picture between two in the line", [R("one") + Symbol + Floating + Symbol + R("two")], 3, 3, 0, 2, Cut),
            ("an anchored picture inside", [R("one") + Floating + R("two")], 2, 4, null, null, R("on") + R("wo")),
            ("an anchored picture at the paragraph's start, a part", [Floating + R("one")], 0, 1, null, null, Floating + R("ne")),
            ("an anchored picture at the paragraph's start, into the next", [Floating + R("one"), R("two")], 0, 1, null, null, Emptied + R("wo")),
            ("a picture in the line there", [Picture + R("one"), R("two")], 0, 1, null, null, Picture + Emptied + R("wo")),
            ("an anchored picture at the paragraph's start, from the one before", [R("one"), Floating + R("two")], 1, 1, null, null, R("o") + R("wo")),
            ("an anchored picture at the paragraph's end, from the one before to it", [R("one"), R("two") + Floating], 1, 3, null, null, R("o") + Emptied),
            ("an anchored picture at the paragraph's end, from the one before", [R("one"), R("two") + Floating], 1, 2, null, null, R("o") + R("o") + Floating),
            ("a paragraph of pictures between", [R("one"), Picture + Floating, R("two")], 3, 0, null, null, Cut),
            ("content of a run between its text", ["<w:r><w:t>one</w:t><w:noBreakHyphen/><w:softHyphen/><w:t>two</w:t></w:r>"], 2, 4, null, null, "<w:r><w:t>on</w:t><w:t>wo</w:t></w:r>"),
            ("a note's reference in a run with text", ["<w:r><w:t>one</w:t><w:footnoteReference w:id=\"2\"/><w:t>two</w:t></w:r>"], 2, 4, null, null, "<w:r><w:t>on</w:t><w:t>wo</w:t></w:r>"),
            ("a note's reference alone", [R("one") + Note + R("two")], 3, 3, 0, 1, Cut),
            ("a control, whatever its lock", [R("one") + Control(R("held")) + R("two")], 2, 4, null, null, R("on") + R("wo")),
            ("marks in a control with their ends outside", [Start(1) + R("one") + Control(End(1) + CommentStart + R("held")) + R("two") + CommentEnd], 2, 4, null, null, Start(1) + R("on") + End(1) + CommentStart + R("wo") + CommentEnd),
            ("a formula, a smart tag, a direction", [R("one") + "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><w:smartTag>" + R("s") + "</w:smartTag><w:bdo w:val=\"rtl\">" + R("b") + "</w:bdo>" + R("two")], 2, 4, null, null, R("on") + R("wo")),
            ("an insertion tracked (stays)", [R("one") + "<w:ins w:id=\"6\" w:author=\"A\">" + R("i") + "</w:ins>" + R("two")], 2, 4, null, null, R("on") + "<w:ins w:id=\"6\" w:author=\"A\">" + R("i") + "</w:ins>" + R("wo")),
            ("a bookmark inside", [R("one") + Start(1) + R("held") + End(1) + R("two")], 2, 8, null, null, R("on") + Emptied + R("wo")),
            ("a bookmark exactly", [R("one") + Start(1) + R("held") + End(1) + R("two")], 3, 7, null, null, R("one") + Start(1) + Emptied + End(1) + R("two")),
            ("a bookmark over all the paragraph", [Start(1) + R("one") + End(1)], 0, 3, null, null, Emptied),
            ("a bookmark from the range's start", [R("one") + Start(1) + R("held") + End(1) + R("two")], 3, 8, null, null, R("one") + Emptied + R("wo")),
            ("a bookmark to the range's end", [R("one") + Start(1) + R("held") + End(1) + R("two")], 2, 7, null, null, R("on") + Emptied + R("two")),
            ("a bookmark's first half", [R("one") + Start(1) + R("held") + End(1) + R("two")], 2, 5, null, null, R("on") + Start(1) + R("ld") + End(1) + R("two")),
            ("a point inside", [R("one") + Start(1) + End(1) + R("two")], 2, 4, null, null, R("on") + R("wo")),
            ("a point at the start", [R("one") + Start(1) + End(1) + R("two")], 3, 4, null, null, R("one") + R("wo")),
            ("a point at the end", [R("one") + Start(1) + End(1) + R("two")], 2, 3, null, null, R("on") + Start(1) + End(1) + R("two")),
            ("a heading's reference mark in one paragraph", [R("one") + Start(1, "__RefHeading___Toc1_2") + End(1) + R("two")], 2, 4, null, null, R("on") + Start(1, "__RefHeading___Toc1_2") + End(1) + R("wo")),
            ("the same over paragraphs", [R("one") + Start(1, "__RefHeading___Toc1_2") + End(1), R("two")], 2, 1, null, null, R("on") + R("wo")),
            ("bookmarks from the first paragraph to the last", [R("one") + Start(1), Start(2) + R("x") + End(3), End(1) + R("two") + End(2)], 2, 1, null, null, R("on") + Start(2) + End(3) + R("wo") + End(2)),
            ("a picture's own bookmark", [R("one") + Picture + Start(1) + End(1) + R("two")], 3, 4, 1, null, R("one") + Picture + R("wo")),
        ];
        foreach (var one in cases)
        {
            string left;
            try
            {
                left = string.Concat(DocxParagraphEditor.ReplaceRange([.. one.Paragraphs.Select(content => $"<w:p>{content}</w:p>")], one.From, one.To, [""], false, false, null, new DocxRangePlaces(one.StartPlaces, one.EndPlaces)));
            }
            catch (DocxEditRefusedException refused) { left = refused.Message; }
            bool isLeft = left == $"<w:p>{(one.Left == Cut ? R("one") + R("two") : one.Left)}</w:p>";
            TestReport.Check(isLeft, $"{one.Name}: {left}");
        }
        string half = "";
        try { DocxParagraphEditor.ReplaceRange([P(R("one") + Control("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>") + R("two"))], 2, 4, [""]); }
        catch (DocxEditRefusedException refused) { half = refused.Reason.ToString(); }
        TestReport.Check(half == "Field", $"a control holding one end of a field is refused ({half})");
        string replaced = DocxParagraphEditor.ReplaceTextDeletingNotes($"<w:p>{R("one") + Picture + Start(1) + End(1) + R("two")}</w:p>", 2, 2, "", isMatch: true);
        TestReport.Check(replaced == $"<w:p>{R("on") + Picture + Start(1) + End(1) + R("wo")}</w:p>", $"a find's match over a picture and a bookmark leaves them: {replaced}");
    }

    /// <summary>Random paragraphs of characters, objects and marks, a random range: what is left is what a plain walk over them, item by item, leaves.</summary>
    private static void RandomObjects(int seed)
    {
        var random = new Random(seed);
        int made = 0, wrong = 0;
        for (int round = 0; round < 6000 && wrong < 3; round++)
        {
            int count = random.Next(1, 5), ids = random.Next(1, 5);
            var paragraphs = new List<List<string>>();       // "a" a character, "i" "f" "s" "c" objects ("f" has no place), "n" an insertion (stays), "S1" "E1" the ends of a mark
            for (int i = 0; i < count; i++)
                paragraphs.Add([.. Enumerable.Range(0, random.Next(0, 7)).Select(_ => random.Next(5) switch { < 2 => "a", 2 => "ifscn"[random.Next(5)].ToString(), _ => "" })]);
            for (int id = 1; id <= ids; id++)
            {
                (int first, int second) = (random.Next(count), random.Next(count));
                if (first > second) (first, second) = (second, first);
                int at = random.Next(paragraphs[first].Count + 1), end = first == second ? random.Next(at, paragraphs[first].Count + 1) + 1 : random.Next(paragraphs[second].Count + 1);
                paragraphs[first].Insert(at, "S" + id);
                paragraphs[second].Insert(end, "E" + id);
            }
            foreach (List<string> paragraph in paragraphs) paragraph.RemoveAll(atom => atom.Length == 0);
            int LengthOf(int i) => paragraphs[i].Count(atom => atom == "a");
            int from = random.Next(LengthOf(0) + 1), to = random.Next(count == 1 ? from : 0, LengthOf(count - 1) + 1);
            int ItemsAt(int i, int place)
            {
                int position = 0, items = 0;
                foreach (string atom in paragraphs[i]) if (atom == "a") position++; else if (position == place && atom.Length == 1 && atom != "f") items++;
                return items;
            }
            int startItems = random.Next(ItemsAt(0, from) + 1), endItems = random.Next(count == 1 && from == to ? startItems : 0, ItemsAt(count - 1, to) + 1);
            if (count == 1 && from == to && startItems == endItems) continue;
            bool isWhole = from == 0 && to == LengthOf(count - 1);

            // the walk: each atom before (0), at the start (1), inside (2), at the end (3) or after (4)
            var places = new Dictionary<(int, int), int>();
            for (int i = 0; i < count; i++)
                for (int k = 0, position = 0, index = 0; k < paragraphs[i].Count; k++)
                {
                    string atom = paragraphs[i][k];
                    int toStart = i > 0 ? 1 : position != from ? position.CompareTo(from) : index.CompareTo(startItems);
                    int toEnd = i < count - 1 ? -1 : position != to ? position.CompareTo(to) : index.CompareTo(endItems);
                    if (atom.Length == 1 && atom != "a" && toStart == 0) toStart = 1;      // the item after the edge
                    if (atom == "a") (toStart, toEnd) = (i > 0 || position >= from ? 1 : -1, i < count - 1 || position < to ? -1 : 1);
                    if (atom == "f")
                    {
                        if (i == 0 && position == from) toStart = index > startItems || (count > 1 && from == 0 && startItems == 0) ? 1 : -1;
                        if (i == count - 1 && position == to) toEnd = index < endItems || (count > 1 && to == LengthOf(i) && endItems == ItemsAt(i, to)) ? -1 : 1;
                    }
                    places[(i, k)] = toStart < 0 ? 0 : toEnd > 0 ? 4 : toStart == 0 ? 1 : toEnd == 0 ? 3 : 2;
                    if (atom == "a") (position, index) = (position + 1, 0); else if (atom.Length == 1 && atom != "f") index++;
                }
            var goes = new HashSet<string>();
            for (int id = 1; id <= ids; id++)
            {
                int PlaceOf(string atom) => places.First(one => paragraphs[one.Key.Item1][one.Key.Item2] == atom).Value;
                int start = PlaceOf("S" + id), end = PlaceOf("E" + id);
                if (start is 0 or 4 || end is 0 or 4) continue;
                if (start == 2 || end == 2 || (start == end ? start == 1 : isWhole)) goes.UnionWith(["S" + id, "E" + id]);
            }
            string Xml(string atom) => atom[0] switch { 'a' => "<w:r><w:t>a</w:t></w:r>", 'i' => Picture, 'f' => Floating, 's' => Symbol, 'c' => Control(R("held")), 'n' => $"<w:ins w:id=\"6\" w:author=\"A\">{R("i")}</w:ins>", 'S' => Start(int.Parse(atom.Substring(1))), _ => End(int.Parse(atom.Substring(1))) };
            string expected = string.Concat(Enumerable.Range(0, count).SelectMany(i => paragraphs[i].Where((atom, k) => atom.Length == 1 ? atom == "n" || places[(i, k)] != 2 : !goes.Contains(atom)).Select(Xml)));
            string left = string.Concat(DocxParagraphEditor.ReplaceRange([.. paragraphs.Select(atoms => $"<w:p>{string.Concat(atoms.Select(Xml))}</w:p>")], from, to, [""], false, false, null, new DocxRangePlaces(startItems, endItems)));
            left = left.Replace("<w:r></w:r>", "");
            made++;
            if (left == $"<w:p>{expected}</w:p>") continue;
            wrong++;
            TestReport.Check(false, $"{string.Join(" | ", paragraphs.Select(atoms => string.Join(" ", atoms)))} from {from}:{startItems} to {to}:{endItems}: {left}, not {expected}");
        }
        TestReport.Check(wrong == 0, $"{made} random ranges over objects and marks leave what a walk over them leaves");
    }


    /// <summary>The same through the document: a control over paragraphs and a table go, marks between the paragraphs, one undo step with every byte back, the journal read again.</summary>
    private static void ObjectsInDocument(string folder)
    {
        string table = "<w:tbl><w:tr><w:tc>" + P(Start(4) + R("cell")) + "</w:tc></w:tr></w:tbl>";
        string body = P(R("first")) + Start(3) + P(Picture + Floating + R("x")) + Control(P(R("in")) + P(End(3) + R("a control"))) + table + P(R("last") + End(4) + Symbol) + P(R("after"));
        using DocxWindowedDocument document = Open(folder, "objects.docx", body);
        string[] Blocks() => [.. Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest)];
        string[] before = Blocks();
        int last = Array.FindIndex(before, xml => xml.Contains("last", StringComparison.Ordinal));
        document.CheckDelete(0, 2, last, 2);
        string joined = Deleted(document, 0, 2, last, 2);
        TestReport.Check(joined == P(R("fi") + Start(4) + R("st") + End(4) + Symbol) && document.BlockCount == before.Length - last && document.LiveIndexMatchesFreshScan(out _), $"a control over paragraphs, a table and a bookmark between go: {joined}");
        document.Undo();
        TestReport.Check(Blocks().SequenceEqual(before) && !document.CanUndo, "one undo brings every byte back");
        document.ApplyParagraphEdit(last, new DocxParagraphReplaceRange(4, last, 4, [""]) { PlacesBefore = 0, EndPlacesBefore = 1 });
        string without = document.BlockXmlForTest(last);
        document.Undo();
        TestReport.Check(without == P(R("last") + End(4)) && Blocks().SequenceEqual(before), $"the symbol alone deleted and undone: {without}");
        string cells = DocxTableEditor.ReplaceRange("<w:tbl><w:tr><w:tc>" + P(R("ab") + Picture) + "</w:tc><w:tc>" + P(Floating + Symbol + R("cd")) + "</w:tc></w:tr></w:tbl>", 1, 4, [""]);
        TestReport.Check(!cells.Contains("drawing", StringComparison.Ordinal) && !cells.Contains("w:sym", StringComparison.Ordinal), $"pictures at the edges between two cells the range runs over go: {cells}");
        IReadOnlyList<string> note = DocxNoteFields.WithRange([$"<w:p><w:r><w:footnoteRef/></w:r>{R("ab") + Picture + Symbol}</w:p>"], 2, 2, [""], new DocxRangePlaces(0, 1));
        TestReport.Check(note[0] == $"<w:p><w:r><w:footnoteRef/></w:r>{R("ab") + Symbol}</w:p>", $"a picture alone in a note: {note[0]}");
        // the journal keeps which of them the range takes
        string path = Path.Combine(folder, "objects.docx"), journals = Path.Combine(folder, "objects-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string left;
        using (DocxWindowedDocument edited = DocxWindowedDocument.Open(path, InMemory))
        {
            edited.ScanAhead(int.MaxValue);
            edited.AttachJournal(journals);
            edited.ApplyParagraphEdit(2, new DocxParagraphReplaceRange(0, 2, 1, [""]) { PlacesBefore = 1 });
            left = edited.BlockXmlForTest(2);
        }
        using (DocxWindowedDocument again = DocxWindowedDocument.Open(path, InMemory))
        {
            again.ScanAhead(int.MaxValue);
            TestReport.Check(again.AttachJournal(journals) == DocxEditJournalState.Recoverable && again.BlockXmlForTest(2) == left && left.Contains(":inline", StringComparison.Ordinal), $"replayed from the journal: {again.BlockXmlForTest(2)}");
        }
        document.CheckDelete(0, DocxParagraphReplaceRange.DocumentEdge, document.BlockCount - 2, DocxParagraphReplaceRange.DocumentEdge);
    }

    /// <summary>Every paragraph the pass over the bytes takes leaves what editing it leaves; the others it hands over.</summary>
    private static void LikeOneByOne()
    {
        (string Content, bool Passed)[] cases =
        [
            ("", true), ("<w:r/>", true), ("<w:r></w:r>", true), ("<w:r w:rsidR=\"a>b\"><w:t/></w:r>", true), ("<w:r><w:t xml:space='preserve'> a </w:t></w:r>", true),
            ("<w:bookmarkStart w:name='a>b\"c' w:id=\"1\" /><w:bookmarkEnd w:id=\"1\"/>", true), ("<w:r><w:rPr/><w:lastRenderedPageBreak/><w:t>a</w:t><w:cr/></w:r>", true),
            ("<w:r><w:rPr><w:b/><w:rPrChange w:id=\"5\" w:author=\"A\"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>c</w:t></w:r>", false),
            ("<w:bookmarkStart w:id=\"1\" w:name=\"x\"></w:bookmarkStart>", false), ("<w:r><w:footnoteReference w:id=\"2\"/></w:r>", true),
            ("<w:r><w:t>a</w:t><w:footnoteReference w:id=\"2\"/></w:r>", true), ("<w:r><w:noBreakHyphen/></w:r>", true),
            (Picture + Floating + Symbol + Start(1) + Start(2) + End(1), true), ("<w:r><w:pict><w:txbxContent><w:p><w:r><w:pict/><w:pict a='>'><v/></w:pict><w:picture/></w:r></w:p></w:txbxContent></w:pict><w:t>a</w:t></w:r>", true),
            ("<w:r><mc:AlternateContent><w:drawing/></mc:AlternateContent><w:softHyphen/><w:ptab w:alignment=\"left\"/></w:r>", true), ("<w:permStart w:id=\"1\"/><w:permEnd w:id=\"1\"/>" + End(1) + Start(77), true),
            (Start(4) + Control(R("a") + End(4) + Start(5)), false), ("<w:r><!-- </w:r> --><w:t>z</w:t></w:r>", false),
            ("<w:ins w:id=\"6\" w:author=\"A\"><w:r><w:t>i</w:t></w:r></w:ins>", false), ("<w:hyperlink w:anchor=\"t\"><w:r><w:t>l</w:t></w:r></w:hyperlink>", false),
        ];
        foreach (var (content, isPassed) in cases)
            foreach (string properties in new[] { "", "<w:pPr/>", "<w:pPr><w:pStyle w:val=\"x\"/><w:rPr><w:b/></w:rPr></w:pPr>" })
            {
                string xml = $"<w:p w:rsidR=\"1\">{properties}{content}</w:p>";
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
                var pass = new DocxTakenOutParagraphs();
                int length = pass.Pass(bytes);
                string left = string.Concat(pass.WhatStays()), edited = DocxTakenOutParagraphs.WhatStays(xml);
                bool isCutKnown = Enumerable.Range(0, bytes.Length).All(count => new DocxTakenOutParagraphs().Pass(bytes.AsSpan(0, count)) is DocxTakenOutParagraphs.IsCut or DocxTakenOutParagraphs.IsOther
                                                                                 && (!isPassed || new DocxTakenOutParagraphs().Pass(bytes.AsSpan(0, count)) == DocxTakenOutParagraphs.IsCut));
                TestReport.Check((isPassed ? length == bytes.Length && left == edited : length < 0 && left == "") && isCutKnown, $"passed {length}, '{left}' / edited '{edited}', cut anywhere told: {isCutKnown}: {xml}");
            }
        TestReport.Check(new DocxTakenOutParagraphs().Pass(System.Text.Encoding.UTF8.GetBytes("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>")) == DocxTakenOutParagraphs.IsOther, "a section break is not passed over");
    }

    /// <summary>A place past the last paragraph's text names that paragraph, whatever lies between.</summary>
    private static void PlaceNamed()
    {
        int named = -1;
        try { DocxParagraphEditor.ReplaceRange([P(R("a")), P(R("b")), P(R("c")), P(R("d"))], 0, 9, [""]); }
        catch (DocxPlaceOutsideParagraphException outside) { named = outside.Paragraph; }
        TestReport.Check(named == 3, $"a place past the last of four paragraphs is told as the fourth's ({named})");
    }

    /// <summary>Paragraphs cut by the window the range is read in, and one larger than it.</summary>
    private static void LongParagraphs(string folder)
    {
        var body = new System.Text.StringBuilder(P(R("first")));
        var marks = new System.Text.StringBuilder();
        for (int i = 0; i < 60; i++)
        {
            string mark = $"<w:bookmarkStart w:id=\"{i}\" w:name=\"b{i}\"/><w:bookmarkEnd w:id=\"{i}\"/>";
            string open = $"<w:bookmarkEnd w:id=\"{1000 + i}\"/>";
            marks.Append(open);
            mark += open;
            body.Append(P(R(new string('x', i == 30 ? 700_000 : 9_000 + i * 131)) + mark + (i % 7 == 0 ? "<w:hyperlink w:anchor=\"t\">" + R("link") + "</w:hyperlink>" : "")));
        }
        using DocxWindowedDocument document = Open(folder, "long.docx", body + P(R("last")));
        string joined = Deleted(document, 0, 2, 61, 2);
        TestReport.Check(joined == P(R("fi") + marks + R("st")), $"paragraphs cut by the window, and one longer than it, leave their marks ({joined.Length} characters)");
    }

    /// <summary>An empty paragraph written as one tag, with white space or a comment after it in its block, takes the text joined to it inside.</summary>
    private static void AfterEmptyParagraph(string folder)
    {
        using DocxWindowedDocument document = Open(folder, "empty.docx", "<w:p/>\n  " + P(R("one")) + "<w:p/><!-- c -->" + P("<w:bookmarkEnd w:id=\"1\"/>") + "<w:p/>" + P(R("two")));
        TestReport.Check(document.BlockCount == 7, $"seven blocks ({document.BlockCount})");
        string first = "", second = "";
        try
        {
            second = Deleted(document, 2, 0, 4, 0);
            first = Deleted(document, 0, 0, 1, 1);
        }
        catch (DocxEditRefusedException refused) { first = refused.Message; }
        TestReport.Check(first.TrimEnd() == P(R("ne")) && second == "<w:p><w:bookmarkEnd w:id=\"1\"/></w:p><!-- c -->", $"joined inside the paragraph's own tags: {first.TrimEnd()} | {second}");
    }

    /// <summary>A mark between two paragraphs, a table and a content control between the ends; tags closed with white space in them.</summary>
    private static void BetweenTheEnds(string folder)
    {
        string table = "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>" + P(R("cell")) + "</w:tc></w:tr></w:tbl>", control = "<w:sdt><w:sdtContent>" + P(R("held")) + "</w:sdtContent></w:sdt>";
        using DocxWindowedDocument document = Open(folder, "between.docx", P("<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>" + R("first")) + P(R("two")) + "<w:bookmarkEnd w:id=\"1\"/>" + P(R("three")) + table + P(R("last")) + control + P(R("after")));
        string[] Blocks() => [.. Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest)];
        string[] before = Blocks();
        int last = Array.FindIndex(before, xml => xml.Contains("last", StringComparison.Ordinal));
        string joined = Deleted(document, 0, 2, last, 2), next = document.BlockXmlForTest(1);
        TestReport.Check(joined == P("<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>" + R("fi") + "<w:bookmarkEnd w:id=\"1\"/>" + R("st")) && next == control && document.LiveIndexMatchesFreshScan(out _),
                         $"a mark between two paragraphs stays where the range was, a table between goes: {joined}{next}");
        document.Undo();
        TestReport.Check(Blocks().SequenceEqual(before) && document.LiveIndexMatchesFreshScan(out _), "undone, block for block");
        joined = Deleted(document, 0, 2, before.Length - 2, 2);
        TestReport.Check(joined == P("<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>" + R("fi") + "<w:bookmarkEnd w:id=\"1\"/>" + R("ter")) && document.LiveIndexMatchesFreshScan(out _), $"a content control between goes: {joined}");
        document.Undo();
        TestReport.Check(Blocks().SequenceEqual(before) && document.LiveIndexMatchesFreshScan(out _), "undone, block for block");
        // forty bookmarks in a paragraph, one of them ends in the next, one began before the range
        string Start(int id) => $"<w:bookmarkStart w:id=\"{id}\" w:name=\"m{id}\"/>";
        string End(int id) => $"<w:bookmarkEnd w:id=\"{id}\"/>";
        using DocxWindowedDocument many = Open(folder, "many.docx", P(Start(99) + R("first")) + P(string.Concat(Enumerable.Range(1, 40).Select(Start)) + R("x") + string.Concat(Enumerable.Range(2, 39).Select(End)))
            + P(End(1) + End(99) + Start(50) + R("y")) + P(R("last") + End(50)));
        joined = Deleted(many, 0, 2, 3, 2);
        TestReport.Check(joined == P(Start(99) + R("fi") + End(99) + Start(50) + R("st") + End(50)), $"of many marks in a paragraph those with both ends in the range go: {joined}");
        using DocxWindowedDocument spaced = Open(folder, "spaced.docx", P(R("first")) + P(R("x")) + "<w:p><w:pPr><w:jc w:val=\"left\"/></w:pPr ><w:bookmarkStart w:id=\"1\" w:name=\"a\"/>" + R("two") + "</w:p>"
            + "<w:p><w:r><w:rPr><w:b/></w:rPr ><w:t>three</w:t></w:r><w:bookmarkStart w:id=\"2\" w:name=\"b\"/></w:p>" + P(R("four")) + P(R("last") + "<w:bookmarkEnd w:id=\"1\"/><w:bookmarkEnd w:id=\"2\"/>"));
        joined = Deleted(spaced, 0, 2, 5, 2);
        TestReport.Check(joined == P(R("fi") + "<w:bookmarkStart w:id=\"1\" w:name=\"a\"/><w:bookmarkStart w:id=\"2\" w:name=\"b\"/>" + R("st") + "<w:bookmarkEnd w:id=\"1\"/><w:bookmarkEnd w:id=\"2\"/>"),
                         $"properties closed with white space in the tag end there, the marks after them are not lost: {joined}");
    }

    /// <summary>Pairs of marks anywhere in a text with tables (in paragraphs, between them, in cells), random ranges replaced: a pair goes or stays as one, never its end before its start.</summary>
    private static void MarksInOrder(string folder, int seed)
    {
        // as Word leaves them (scripts/word-marks-order-probe.ps1, run): the start where the range was. From the table's own start on (Word empties its cells and keeps it there; here the table goes) the start comes before the paragraph behind it, which is the range's first
        using (DocxWindowedDocument one = Open(folder, "order-word.docx", P(R("xx")) + "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>" + P(Start(1) + R("held")) + "</w:tc></w:tr></w:tbl>" + P(R("y") + End(1) + R("y")) + P(R("z"))))
        {
            string over = Deleted(one, 0, 1, 2, 0), wanted = P(R("x") + Start(1) + R("y") + End(1) + R("y"));
            one.Undo();
            string fromTable = Deleted(one, 1, 0, 2, 0);
            TestReport.Check(over == wanted && fromTable == P(Start(1) + R("y") + End(1) + R("y")), $"a bookmark that starts in a table that goes, its end behind the range: {over} {fromTable}");
        }
        // a comment whose reference is outside stays with both ends (Word, the same run); one wholly in the table goes; one with a part outside stays whole (Word lets it go with its reference: the comments' piece)
        const string Reference = "<w:r><w:commentReference w:id=\"7\"/></w:r>", From = "<w:commentRangeStart w:id=\"7\"/>", To = "<w:commentRangeEnd w:id=\"7\"/>";
        foreach ((string what, string first, string cell, string second, string left) in new[] {
            ("begun in the table", R("xx"), From + R("held"), R("y") + To + Reference + R("y"), R("x") + From + R("y") + To + Reference + R("y")),
            ("both ends in the table, the reference behind it", R("xx"), From + R("held") + To, Reference + R("yy"), R("x") + From + To + Reference + R("yy")),
            ("wholly in the table", R("xx"), From + R("held") + To + Reference, R("yy"), R("x") + R("yy")),
            ("its reference alone, in the table", R("xx"), R("held") + Reference, R("yy"), R("x") + R("yy")),
            ("ended in the table", From + R("xx"), R("held") + To + Reference, R("yy"), From + R("x") + To + Reference + R("yy")) })
        {
            using DocxWindowedDocument one = Open(folder, "comment-table.docx", P(first) + "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>" + P(cell) + "</w:tc></w:tr></w:tbl>" + P(second) + P(R("z")));
            string over = Deleted(one, 0, 1, 2, 0);
            TestReport.Check(over == P(left), $"a comment {what}, the table deleted with text on both sides: {over}");
        }
        const string by = "w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"";
        (string Start, string End)[] kinds = [("<w:bookmarkStart w:id=\"{0}\" w:name=\"m{0}\"/>", "<w:bookmarkEnd w:id=\"{0}\"/>"), ("<w:permStart w:id=\"{0}\" w:edGrp=\"everyone\"/>", "<w:permEnd w:id=\"{0}\"/>"),
            ("<w:moveFromRangeStart w:id=\"{0}\" " + by + " w:name=\"m{0}\"/>", "<w:moveFromRangeEnd w:id=\"{0}\"/>"), ("<w:customXmlInsRangeStart w:id=\"{0}\" " + by + "/>", "<w:customXmlInsRangeEnd w:id=\"{0}\"/>"),
            ("<w:commentRangeStart w:id=\"{0}\"/>", "<w:commentRangeEnd w:id=\"{0}\"/><w:r><w:commentReference w:id=\"{0}\"/></w:r>")];
        var random = new Random(seed);
        var wrong = new List<string>();
        int made = 0, refused = 0;
        for (int round = 0; round < 60; round++)
        {
            const int Pairs = 10;
            // a body with numbered places, then marks at them
            int places = 0;
            string Place() => $"[{places++}]";
            string Text() => $"<w:p>{Place()}{R("ab")}{Place()}{R("cd")}{Place()}</w:p>";
            string Cell(bool deep) => "<w:tc>" + (deep && random.Next(4) == 0 ? Grid(false) : "") + Text() + (random.Next(3) == 0 ? Place() + Text() : "") + "</w:tc>";
            string Grid(bool deep) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/><w:gridCol w:w=\"900\"/></w:tblGrid>" + string.Concat(Enumerable.Range(0, 2).Select(_ => $"<w:tr>{Cell(deep)}{Cell(deep)}</w:tr>")) + "</w:tbl>";
            string body = random.Next(3) == 0 ? Grid(true) : Text();
            for (int i = 0; i < 5; i++) body += (random.Next(3) == 0 ? Place() : "") + (random.Next(3) == 0 && !body.EndsWith("</w:tbl>", StringComparison.Ordinal) ? Grid(true) : Text());
            body += Text();
            string[] at = [.. Enumerable.Repeat("", places)];
            for (int id = 1; id <= Pairs; id++)
            {
                int one = random.Next(places), other = Math.Min(places - 1, one + random.Next(places / 2));
                at[one] += string.Format(kinds[id % kinds.Length].Start, id);
                at[other] += string.Format(kinds[id % kinds.Length].End, id);
            }
            body = System.Text.RegularExpressions.Regex.Replace(body, @"\[(\d+)\]", match => at[int.Parse(match.Groups[1].Value)]);
            using DocxWindowedDocument document = Open(folder, "order.docx", body);
            string All() => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest));
            string original = All();
            for (int edit = 0; edit < 25; edit++)
            {
                int[] blocks = [.. Enumerable.Range(0, document.BlockCount).Where(block => document.BlockXmlForTest(block) is { } xml && (xml.StartsWith("<w:p", StringComparison.Ordinal) && !xml.StartsWith("<w:perm", StringComparison.Ordinal) || xml.StartsWith("<w:tbl", StringComparison.Ordinal)))];
                int first = random.Next(blocks.Length), last = Math.Min(blocks.Length - 1, first + random.Next(4));
                int from = random.Next(document.ParagraphText(blocks[first]).Length + 1), to = random.Next(document.ParagraphText(blocks[last]).Length + 1);
                if (random.Next(3) == 0) from = 0;
                if (first == last && to < from) (from, to) = (to, from);
                string what = $"round {round}, {blocks[first]}:{from}..{blocks[last]}:{to}", before = All();
                try
                {
                    document.ApplyParagraphEdit(blocks[first], random.Next(5) == 0 && first < last && document.BlockXmlForTest(blocks[first]).StartsWith("<w:p>", StringComparison.Ordinal) ? new DocxParagraphJoinNext()
                        : new DocxParagraphReplaceRange(from, blocks[last], to, random.Next(3) switch { 0 => [""], 1 => ["", ""], _ => ["x", "y"] }));
                }
                catch (DocxEditRefusedException) { refused++; continue; }
                made++;
                string xml = All();
                for (int id = 1; id <= Pairs; id++)
                {
                    int start = xml.IndexOf("Start w:id=\"" + id + "\"", StringComparison.Ordinal), end = xml.IndexOf("End w:id=\"" + id + "\"", StringComparison.Ordinal);
                    if (start < 0 == end < 0 && start <= end) continue;
                    wrong.Add($"{what}: {id}: {(start < 0 ? "an end alone" : end < 0 ? "a start alone" : "the end before the start")} {(wrong.Count < 3 ? "\n        " + before + "\n        " + xml : "")}");
                }
                if (xml.Length > 0 && wrong.Count > 0 && wrong[wrong.Count - 1].StartsWith(what, StringComparison.Ordinal) || random.Next(3) == 0) document.Undo();
            }
            while (document.CanUndo) document.Undo();
            if (All() != original) wrong.Add($"round {round}: not undone");
        }
        TestReport.Check(wrong.Count == 0 && made > 800, $"marks with two ends in {made} random edits ({refused} refused): {wrong.Count} wrong{string.Concat(wrong.Take(8).Select(one => "\n      " + one))}");
    }

    /// <summary>A delete of paragraphs of several index spans, its undo, redo and undo again: no scan of the body, the records put back with their anchors.</summary>
    private static void Local(string folder)
    {
        const string Styles = "<w:style w:type=\"paragraph\" w:styleId=\"Q\"><w:name w:val=\"Q\"/></w:style>";
        string paragraph = "<w:p><w:pPr><w:pStyle w:val=\"Q\"/></w:pPr>" + R("some ordinary text of a paragraph in the middle of a long document") + "</w:p>";
        foreach ((string what, int count, int from, int to) in new[] { ("a third of the body", 24_000, 8_000, 16_000), ("all of it", 9_000, 0, 8_999) })
        {
            using DocxWindowedDocument document = Open(folder, "local.docx", string.Concat(Enumerable.Repeat(paragraph, count)), Styles);
            document.ApplyParagraphEdit(from, new DocxParagraphReplaceText(0, 0, "t"));       // the body held
            int anchors = document.CurrentIndex.AnchorCount, rescans = DocxWindowedDocument.WholeRescansForTest, back = DocxWindowedDocument.BlocksPutBackForTest;
            document.CheckDelete(from, 3, to, 3);
            document.ApplyParagraphEdit(from, new DocxParagraphReplaceRange(3, to, 3, [""]));
            bool deleted = document.BlockCount == count + 1 - (to - from) && document.LiveIndexMatchesFreshScan(out _);
            document.Undo(out DocxUndoneChange? change);
            DocxBlocksChange told = change!.Blocks[0];
            bool undone = document.LiveIndexMatchesFreshScan(out string problem);
            document.Redo();
            bool redone = document.LiveIndexMatchesFreshScan(out _);
            document.Undo();
            TestReport.Check(deleted && undone && redone && document.LiveIndexMatchesFreshScan(out problem) && document.BlockCount == count + 1, $"{what}: deleted, undone, redone and undone, the index is a fresh scan's {problem}");
            TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans && DocxWindowedDocument.BlocksPutBackForTest == back + 2 && document.CurrentIndex.AnchorCount == anchors,
                             $"{what}: no scan of the body ({DocxWindowedDocument.WholeRescansForTest - rescans}), the records put back ({DocxWindowedDocument.BlocksPutBackForTest - back}) with their anchors ({document.CurrentIndex.AnchorCount} of {anchors})");
            TestReport.Check(told is { IsWhole: false, Renumbered: null, NotesFrom: null, RenumbersFrom: null } && told.First == from && told.OldLast == from && told.NewLast == to, $"{what}: the undo tells the blocks it put back, and that nothing after them is numbered otherwise ({told})");
        }
    }

    /// <summary>What a delete keeps for its undo after many scattered edits, and that a save, whose index is another, lets go of it though the step is still there.</summary>
    private static void LetGo(string folder)
    {
        const int Blocks = 9_000, Edits = 3_000;
        (DocxEditHistory history, int pieces) = Saved();
        for (int i = 0; i < 5 && DocxBlockRecordTree.LastHeldForTest!.IsAlive; i++) { GC.Collect(); GC.WaitForPendingFinalizers(); }
        TestReport.Check(pieces > Edits && !DocxBlockRecordTree.LastHeldForTest!.IsAlive,
                         $"{pieces} pieces kept for the undo ({(long)pieces * System.Runtime.CompilerServices.Unsafe.SizeOf<DocxBlockRecordTree.Piece>() / 1024} KB), let go of by the save");
        using DocxWindowedDocument again = DocxWindowedDocument.Open(Path.Combine(folder, "let-go.docx"), InMemory);
        again.AdoptEditHistory(history);
        again.ScanAhead(int.MaxValue);
        int blocks = again.BlockCount;
        again.Undo();
        TestReport.Check(blocks == 3 && again.BlockCount == Blocks + 1 && again.LiveIndexMatchesFreshScan(out _), $"and the undo after it brings the blocks back ({blocks}, {again.BlockCount})");

        // (a method of its own: nothing of the document is left on this one's stack)
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        (DocxEditHistory, int) Saved()
        {
            using DocxWindowedDocument document = Open(folder, "let-go.docx", string.Concat(Enumerable.Repeat(P(R("some ordinary text")), Blocks)));
            for (int i = 0; i < Edits; i++) document.ApplyParagraphEdit((int)(i * 2_654_435_761L % Blocks), new DocxParagraphReplaceText(0, 0, "t"));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(0, Blocks - 1, 0, [""]));
            int count = ((Array)DocxBlockRecordTree.LastHeldForTest!.Target!).Length;
            document.SaveEdits();
            return (document.TakeEditHistory()!, count);
        }
    }

    private static void Random(string folder, int edits, int seed)
    {
        string path = Path.Combine(folder, "random.docx");
        File.Delete(path);
        DocxListEditStressTest.Write(path, 8000, withHeadings: true);
        var random = new Random(seed);
        int keepsFrom = DocxWindowedDocument.KeepsTakenFrom, back = DocxWindowedDocument.BlocksPutBackForTest, made = 0, refused = 0, failures = 0;
        DocxWindowedDocument.KeepsTakenFrom = 1;
        try
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));      // the live body made
            TestReport.Check(document.Headings.Count > 200 && document.CurrentIndex.PageAnchors.Length > 100, $"headings ({document.Headings.Count}) and page breaks of a last drawing ({document.CurrentIndex.PageAnchors.Length}) are among the blocks");
            for (int edit = 0; edit < edits && failures == 0; edit++)
            {
                int block = 1 + random.Next(document.BlockCount - 3), kind = random.Next(100);
                string what = "", xml = document.BlockXmlForTest(block);
                try
                {
                    if (kind < 30)
                    {
                        int end = Math.Min(document.BlockCount - 2, block + (random.Next(3) == 0 ? random.Next(2500) : random.Next(60)));
                        what = $"delete {block}..{end}";
                        document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(0, end, 0, random.Next(4) == 0 ? ["typed", "over"] : [""]));
                        made++;
                    }
                    else if (kind < 65) { what = "undo"; document.Undo(); }
                    else if (kind < 80) { what = "redo"; document.Redo(); }
                    else if (kind < 88) { what = "list item put in"; document.SpliceBlocksForTest(block, block, xml + DocxListEditStressTest.ListItem(random.Next(1, 4), random.Next(3), "new item " + edit)); }
                    else if (kind < 94 && !xml.Contains("sectPr", StringComparison.Ordinal)) { what = "list item changed"; document.SpliceBlocksForTest(block, block, DocxListEditStressTest.ListItem(random.Next(1, 4), random.Next(3), "renumbered " + edit)); }
                    else { what = "drawn"; document.RenderBlocks(block, 1); }
                }
                catch (DocxEditRefusedException) { refused++; continue; }
                // spans left to read for the lists meet the edits after: not every edit is followed by a scan
                if (random.Next(3) == 0) continue;
                if (document.LiveIndexMatchesFreshScan(out string problem)) continue;
                failures++;
                TestReport.Check(false, $"edit {edit} ({what}): {problem}");
            }
        }
        finally { DocxWindowedDocument.KeepsTakenFrom = keepsFrom; }
        back = DocxWindowedDocument.BlocksPutBackForTest - back;
        TestReport.Check(failures == 0 && made > 20 && back > 20, $"{made} random deletes ({refused} refused), undos, redos and list edits between them: the index is a fresh scan's, records put back {back} times");
    }
}
