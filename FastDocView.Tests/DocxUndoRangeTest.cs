using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// An edit, its undo and its redo tell the blocks they changed (<see cref="DocxBlocksChange"/>): every block they do not name must draw exactly as before,
/// compared one by one over the whole document.
/// </summary>
public static class DocxUndoRangeTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("An edit, its undo and its redo tell the blocks they changed");
        RunExact();
        RunCarets();
        RunComposed();
        RunRandom(20261223, 500);
        RunRandom(7, 500);
        RunRandom(20261227, 500, contextual: true);
    }

    /// <summary>Known steps: the range is the edit's own, nothing wider.</summary>
    private static void RunExact()
    {
        foreach (bool big in new[] { false, true })
        {
            string where = big ? "over the file" : "held";
            string path = WriteDocument($"undo-range-exact-{big}-v2.docx", 400);
            using DocxWindowedDocument document = Opened(path, big, Fresh("undo-range-exact-journals"), null);
            void Told(string what, int block, DocxParagraphEdit edit, DocxBlocksChange undone, DocxBlocksChange redone)
            {
                int blocks = document.BlockCount;
                DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
                // (after the range up to the end; which list and levels is seen in the drawing, RunRandom)
                DocxBlocksChange To(DocxBlocksChange told) => told.Renumbered is null ? told with { Cells = told.Cells ?? new(0, 0) } : told with { Cells = told.Cells ?? new(0, 0), Renumbered = [told.Renumbered[0] with { End = blocks + told.NewLast - undone.NewLast }] };
                static DocxBlocksChange Plainly(DocxBlocksChange told) => told with { ChangedBlocks = null, IsReadElsewhere = false, Renumbered = told.Renumbered?.Select(one => new DocxListRenumbered(null, 0, one.First, one.End)).ToArray() };
                undone = To(undone);
                redone = To(redone);
                if (!outcome.Changed) { TestReport.Check(false, $"{what} ({where}): nothing changed"); return; }
                document.Undo(out DocxUndoneChange? undo);
                document.Redo(out DocxUndoneChange? redo);
                document.Undo();
                TestReport.Check(undo is { Blocks: [var u], Parts: [] } && Plainly(u) == undone && redo is { Blocks: [var r], Parts: [] } && Plainly(r) == redone && outcome.Told is [var made] && Plainly(made) == redone,
                                 $"{what} ({where}): edit {string.Join(" ", outcome.Told)}, undo {string.Join(" ", undo?.Blocks ?? [])}, redo {string.Join(" ", redo?.Blocks ?? [])}");
            }
            static DocxListRenumbered[] ListFrom(int first) => [new(null, 0, first, 0)];
            DocxBlocksChange One(int block, bool notes = false) => new(block, block, block) { NotesFrom = notes ? block + 1 : null };
            Told("typing in a paragraph", Plain, new DocxParagraphReplaceText(0, 0, "x"), One(Plain), One(Plain));
            Told("typing in a list item", Item, new DocxParagraphReplaceText(0, 0, "x"), One(Item), One(Item));
            Told("bold in a list item", Item, new DocxParagraphFormatRange(0, Item, 4, new DocxRunFormat(Bold: true)), One(Item), One(Item));
            Told("Enter", Plain, new DocxParagraphSplit(0, 2), new(Plain, Plain + 1, Plain), new(Plain, Plain, Plain + 1));
            Told("Enter in a list item", Item, new DocxParagraphSplit(0, 2), new(Item, Item + 1, Item) { Renumbered = ListFrom(Item + 1) }, new(Item, Item, Item + 1) { Renumbered = ListFrom(Item + 2) });
            Told("a join", Plain, new DocxParagraphJoinNext(), new(Plain, Plain, Plain + 1), new(Plain, Plain + 1, Plain));
            Told("lines pasted over paragraphs", 20, new DocxParagraphReplaceRange(1, 22, 1, ["a", "b", "c", "d", "e"]), new(20, 25, 23), new(20, 23, 25));      // the last one takes the first one's style, so the one after it too
            Told("a style on two paragraphs", 20, new DocxParagraphSetStyle(21, "heading 1"), new(19, 22, 22), new(19, 22, 22));      // the ones beside them too: borders, spacing
            Told("a list made", 20, new DocxParagraphSetFormat(21, new DocxParagraphFormat { List = "number:decimal:%1." }), new(19, 22, 22) { Renumbered = ListFrom(23) }, new(19, 22, 22) { Renumbered = ListFrom(23) });
            Told("a footnote", Plain, new DocxParagraphInsertNote(1), One(Plain, notes: true), One(Plain, notes: true));
            Told("a table", Plain, new DocxInsertTable(3, 2, 2), new(Plain, Plain + 2, Plain) { Cells = new(0, 4) }, new(Plain, Plain, Plain + 2) { Cells = new(4, 0) });
            Told("a note's text", Note, new DocxParagraphSetNoteText(0, ["other text"]), One(Note), One(Note));
            Told("typing in a section's last paragraph", SectionEnd, new DocxParagraphReplaceText(0, 0, "x"), One(SectionEnd), One(SectionEnd));
            Told("bold there", SectionEnd, new DocxParagraphFormatRange(0, SectionEnd, 4, new DocxRunFormat(Bold: true)), One(SectionEnd), One(SectionEnd));
            DocxBlocksChange Beside(int block) => new(block - 1, block + 1, block + 1);
            Told("typing in the second of two paragraphs in one border", Bordered, new DocxParagraphReplaceText(0, 0, "x"), One(Bordered), One(Bordered));
            Told("centred", Bordered, new DocxParagraphSetFormat(Bordered, new DocxParagraphFormat { Alignment = "center" }), One(Bordered), One(Bordered));
            Told("its border taken off", Bordered, new DocxParagraphSetFormat(Bordered, new DocxParagraphFormat { Borders = "none" }), Beside(Bordered), Beside(Bordered));
            Told("its spacing", Bordered, new DocxParagraphSetFormat(Bordered, new DocxParagraphFormat { SpaceAfter = 240 }), Beside(Bordered), Beside(Bordered));
            Told("a drop cap's text, drawn in the paragraph after it", DropCap, new DocxParagraphReplaceText(0, 0, "x"), new(DropCap, DropCap + 1, DropCap + 1), new(DropCap, DropCap + 1, DropCap + 1));
            // numbered by itself, in a style with the list: the new style has the list too, so the plain one after it is numbered now (told only when the redo's scan knows the style)
            DocxBlocksChange listed = new(Listed - 1, Listed + 2, Listed + 2) { Renumbered = ListFrom(Listed + 3) };
            Told("a style made of a list item, on the plain one after it too", Listed, new DocxParagraphCreateStyle(Listed + 1, "Of a listed one", 0, int.MaxValue), listed, listed);
            // two styles come with one step; the second does not parse when the redo's scan sets it: the redo fails with nothing left of the first, and works after
            string Definition(string id) => $"<w:style {W} w:type=\"paragraph\" w:styleId=\"{id}\"><w:name w:val=\"{id}\"/><w:rPr><w:b/></w:rPr></w:style>";
            document.ApplyParagraphEdit(Plain, new DocxParagraphReplaceRangeFormatted(0, Plain, 0, [new([new("a")], "PastedOne", Definition("PastedOne")), new([new("b")], "PastedTwo", Definition("PastedTwo")), new([new("c")])]));
            string after = document.BlockXml(Plain) + document.BlockXml(Plain + 1);
            document.Undo();
            bool HasFirst() => document.HasStyleForTest("PastedOne");
            bool hadFirst = HasFirst(), failed = false;
            DocxWindowedDocument.FailScanStyleForTest = "PastedTwo";
            try { document.Redo(); }
            catch (System.Xml.XmlException) { failed = true; }
            finally { DocxWindowedDocument.FailScanStyleForTest = null; }
            bool hasFirst = HasFirst();
            document.Redo();
            TestReport.Check(failed && !hadFirst && !hasFirst && document.BlockXml(Plain) + document.BlockXml(Plain + 1) == after && HasFirst(), $"a redo whose second style does not parse leaves no first ({where}): {failed} {hadFirst} {hasFirst}");
            document.Undo();
            int last = document.BlockCount - 1;
            Told("the note properties: every section's", 0, new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", "upperRoman", 1, WordDocumentNoteRestart.Continuous),
                 new(0, last, last) { IsWhole = true }, new(0, last, last) { IsWhole = true });
        }
    }

    /// <summary>
    /// The caret an undo and a redo leave: where the step was, also after the document is recovered from its journal and after a save.
    /// LibreOffice: unspnd.cxx SwUndoSplitNode, unins.cxx SwUndoInsert, undel.cxx SwUndoDelete (undobj.cxx SwUndRng::SetPaM: the end of the range).
    /// </summary>
    private static void RunCarets()
    {
        const int table = 8;
        (string What, int Block, DocxParagraphEdit[] Edits, DocxCaret Undone, DocxCaret Redone, DocxCaret? SelectedFrom)[] steps =
        [
            ("an Enter", Plain, [new DocxParagraphSplit(0, 4)], new(Plain, 4), new(Plain + 1, 0), null),
            ("an Enter as a range", Plain, [new DocxParagraphReplaceRange(4, Plain, 4, ["", ""])], new(Plain, 4), new(Plain + 1, 0), null),
            ("an Enter with a look chosen at the caret", Plain, [new DocxParagraphEnter(4, new DocxRunFormat(Bold: true))], new(Plain, 4), new(Plain + 1, 0), null),
            ("an Enter in a cell with a look", table, [new DocxParagraphEnter(26, new DocxRunFormat(Bold: true))], new(table, 26), new(table, 27), null),
            ("a selected symbol deleted", Symbol, [new DocxParagraphReplaceRange(9, Symbol, 9, [""]) { PlacesBefore = 0, EndPlacesBefore = 1, OfSelection = true }], new(Symbol, 9, 1), new(Symbol, 9, 0), new(Symbol, 9, 0)),
            ("a letter typed behind a symbol, a second one, and Delete", Symbol, [new DocxParagraphReplaceText(9, 0, "x") { PlacesBefore = 1 }, new DocxParagraphReplaceText(10, 0, "y", ContinuesUndoStep: true) { PlacesBefore = 0 }], new(Symbol, 9, 1), new(Symbol, 11, 0), null),
            ("text with a symbol in it deleted", Symbol, [new DocxParagraphReplaceRange(3, Symbol, 12, [""]) { OfSelection = true }], new(Symbol, 12), new(Symbol, 3), new(Symbol, 3)),
            ("a delete from a paragraph into a table", 37, [new DocxParagraphReplaceRange(3, 38, 5, [""]) { OfSelection = true }], new(38, 5), new(37, 3), new(37, 3)),
            ("a delete from a table into a paragraph", 38, [new DocxParagraphReplaceRange(26, 39, 4, [""]) { OfSelection = true }], new(39, 4), new(38, 26), new(38, 26)),
            ("a delete over a table", 37, [new DocxParagraphReplaceRange(3, 39, 4, [""]) { OfSelection = true }], new(39, 4), new(37, 3), new(37, 3)),
            ("Backspace right after a field that is text", TextField, [new DocxParagraphRemoveField(6, Backward: true)], new(TextField, 6), new(TextField, 6), null),
            ("Delete right before one", TextField, [new DocxParagraphRemoveField(2, Backward: false)], new(TextField, 2), new(TextField, 2), null),
            ("Backspace after one in a cell", TextFieldCell, [new DocxParagraphRemoveField(8, Backward: true)], new(TextFieldCell, 8), new(TextFieldCell, 8), null),
            ("a counter deleted by a key", Counter, [new DocxParagraphReplaceText(CounterAt, 1, "")], new(Counter, CounterAt + 1), new(Counter, CounterAt), null),
            ("a letter before a counter", Counter, [new DocxParagraphReplaceText(CounterAt, 0, "x")], new(Counter, CounterAt), new(Counter, CounterAt + 1), null),
            ("Enter after a counter", Counter, [new DocxParagraphSplit(1, 1)], new(Counter, CounterAt + 1), new(Counter + 1, 0), null),
            ("Enter with a look after a counter", Counter, [new DocxParagraphEnter(CounterAt + 1, new DocxRunFormat(Bold: true))], new(Counter, CounterAt + 1), new(Counter + 1, 0), null),
            ("a join after a counter", Counter, [new DocxParagraphJoinNext()], new(Counter + 1, 0, 0), new(Counter, CounterAt + 1, 0), null),
            ("a selection with a counter in it deleted", Counter, [new DocxParagraphReplaceRange(3, Counter + 1, 5, [""]) { OfSelection = true }], new(Counter + 1, 5), new(Counter, 3), new(Counter, 3)),
            ("a join", Plain, [new DocxParagraphJoinNext()], new(Plain + 1, 0, 0), new(Plain, PlainText, 0), null),
            ("a letter", Plain, [new DocxParagraphReplaceText(4, 0, "x")], new(Plain, 4), new(Plain, 5), null),
            ("a letter beside its like", Plain, [new DocxParagraphReplaceText(3, 0, "a")], new(Plain, 3), new(Plain, 4), null),      // "par|agraph"
            ("typing", Plain, [new DocxParagraphReplaceText(4, 0, "x"), new DocxParagraphReplaceText(5, 0, "yz", ContinuesUndoStep: true)], new(Plain, 4), new(Plain, 7), null),
            ("a Backspace", Plain, [new DocxParagraphReplaceText(3, 1, "")], new(Plain, 4), new(Plain, 3), null),
            ("Backspace held", Plain, [new DocxParagraphReplaceText(3, 1, ""), new DocxParagraphReplaceText(2, 1, "", ContinuesUndoStep: true)], new(Plain, 4), new(Plain, 2), null),
            ("Delete held", Plain, [new DocxParagraphReplaceText(3, 1, ""), new DocxParagraphReplaceText(3, 1, "", ContinuesUndoStep: true)], new(Plain, 5), new(Plain, 3), null),
            ("typing over a selection", Plain, [new DocxParagraphReplaceText(2, 5, "x")], new(Plain, 7), new(Plain, 3), null),
            ("a delete over paragraphs", 20, [new DocxParagraphReplaceRange(3, 22, 5, [""])], new(22, 5), new(20, 3), null),
            ("a paste of lines", 20, [new DocxParagraphReplaceRange(1, 22, 2, ["a", "b", "cde"])], new(22, 2), new(22, 3), null),
            ("bold", 20, [new DocxParagraphFormatRange(2, 21, 6, new DocxRunFormat(Bold: true))], new(21, 6), new(21, 6), null),
            ("a style to the paragraph's end", Plain, [new DocxParagraphSetStyle(Plain, "heading 1")], new(Plain, PlainText), new(Plain, PlainText), null),
            ("a table", Plain, [new DocxInsertTable(3, 2, 2)], new(Plain, 3), new(Plain + 1, 0), null),
            ("two lines in a cell", table, [new DocxParagraphReplaceRange(3, table, 3, ["ab", "c"])], new(table, 3), new(table, 7), null),
            ("Replace All: the end of what changed", Plain, [new DocxParagraphReplacePlain(0, Plain, PlainText, new DocxPlainFind("graph", false, false), new DocxReplaceText("x", false, false))], new(Plain, 9), new(Plain, 5), null),
            ("Replace All by an expression with a group: the same", Plain, [new DocxParagraphReplacePlain(0, Plain, PlainText, new DocxExpressionFind("gra(p)h", false, false), new DocxReplaceText("$1", true, false))], new(Plain, 9), new(Plain, 5), null),
            ("typing in a cell", table, [new DocxParagraphReplaceText(26, 0, "x"), new DocxParagraphReplaceText(27, 0, "yz", ContinuesUndoStep: true)], new(table, 26), new(table, 29), null),
            ("Replace All in the second cell: the end of what changed there", table, [new DocxParagraphReplacePlain(24, table, 47, new DocxPlainFind("graph", false, false), new DocxReplaceText("x", false, false))], new(table, 33), new(table, 29), null),
            ("two letters in place of a selection in a cell", table, [new DocxParagraphReplaceText(26, 3, "ab") { OfSelection = true }], new(table, 29), new(table, 28), new(table, 26)),
            ("the first paragraphs deleted from the document's start", 0, [new DocxParagraphReplaceRange(DocxParagraphReplaceRange.DocumentEdge, 1, 5, [""]) { OfSelection = true }], new(1, 5), new(0, 0), new(0, 0)),
            ("the last ones, to the document's end", 399, [new DocxParagraphReplaceRange(3, 400, DocxParagraphReplaceRange.DocumentEdge, [""]) { OfSelection = true }], new(400, 7), new(399, 3), new(399, 3)),
            ("a letter selected and deleted", Plain, [new DocxParagraphReplaceText(3, 1, "") { OfSelection = true }], new(Plain, 4), new(Plain, 3), new(Plain, 3)),
            ("typing over it, and on", Plain, [new DocxParagraphReplaceText(2, 5, "x") { OfSelection = true }, new DocxParagraphReplaceText(3, 0, "yz", ContinuesUndoStep: true)], new(Plain, 7), new(Plain, 5), new(Plain, 2)),
            ("selected paragraphs deleted", 20, [new DocxParagraphReplaceRange(3, 22, 5, [""]) { OfSelection = true }], new(22, 5), new(20, 3), new(20, 3)),
            ("a rich paste over a selection", 20, [new DocxParagraphReplaceRangeFormatted(1, 21, 2, [new DocxPastedParagraph([new DocxPastedRun("ab", new DocxRunFormat(Bold: true))])]) { OfSelection = true }], new(21, 2), new(20, 3), new(20, 1)),
            ("a paste where nothing is selected", Plain, [new DocxParagraphReplaceRange(3, Plain, 3, ["ab"]) { OfSelection = true }], new(Plain, 3), new(Plain, 5), null),
            ("a selection in a cell deleted", table, [new DocxParagraphReplaceText(1, 2, "") { OfSelection = true }], new(table, 3), new(table, 1), new(table, 1)),
            ("bold over a selection", 20, [new DocxParagraphFormatRange(2, 21, 6, new DocxRunFormat(Bold: true)) { OfSelection = true }], new(21, 6), new(21, 6), new(20, 2)),
            ("bold in a cell", table, [new DocxParagraphFormatRange(1, table, 3, new DocxRunFormat(Bold: true)) { OfSelection = true }], new(table, 3), new(table, 3), new(table, 1)),
            ("a style on a selection", 20, [new DocxParagraphSetStyle(21, "heading 1", null, 3, 2) { OfSelection = true }], new(21, 2), new(21, 2), new(20, 3)),
            ("a style on a whole paragraph", Plain, [new DocxParagraphSetStyle(Plain, "heading 1") { OfSelection = true }], new(Plain, PlainText), new(Plain, PlainText), new(Plain, 0)),
            ("a style at a caret", Plain, [new DocxParagraphSetStyle(Plain, "heading 1", null, 4, 4) { OfSelection = true }], new(Plain, 4), new(Plain, 4), null),
            ("a new style from a selection", 20, [new DocxParagraphCreateStyle(21, "Undo caret", 3, 2) { OfSelection = true }], new(21, 2), new(21, 2), new(20, 3)),
            ("a style as the selection", 20, [new DocxParagraphFormatRange(0, 20, 5, new DocxRunFormat(Bold: true)), new DocxParagraphUpdateStyle(21, "heading 1", 1, 4) { OfSelection = true }], new(21, 4), new(21, 4), new(20, 1)),
            ("a selection centered", 20, [new DocxParagraphSetFormat(22, new DocxParagraphFormat { Alignment = "center" }, 1, 3) { OfSelection = true }], new(22, 3), new(22, 3), new(20, 1)),
            ("a list of a selection", 20, [new DocxParagraphSetFormat(22, new DocxParagraphFormat { List = "bullet:•" }, 1, 3) { OfSelection = true }], new(22, 3), new(22, 3), new(20, 1)),
        ];
        // (a format leaves the same range selected made again; what took text out, a bare caret)
        foreach (bool big in new[] { false, true })
        foreach (string after in new[] { "", ", recovered", ", after a save" })
        {
            string where = (big ? "over the file" : "held") + after;
            var wrong = new List<string>();
            foreach (var step in steps)
            {
                string path = WriteDocument($"undo-caret-{big}.docx", 400), journals = Fresh("undo-caret-journals");
                DocxWindowedDocument document = Opened(path, big, journals, null);
                try
                {
                    foreach (DocxParagraphEdit edit in step.Edits) document.ApplyParagraphEdit(step.Block, edit);
                    if (after == ", after a save")
                    {
                        document.SaveEdits();
                        DocxEditHistory? history = document.TakeEditHistory();
                        document.Dispose();
                        document = Opened(path, big, journals, history);
                    }
                    else if (after.Length > 0)
                    {
                        document.Dispose();
                        document = Opened(path, big, journals, null);
                    }
                    document.Undo(out DocxUndoneChange? undo);
                    document.Redo(out DocxUndoneChange? redo);
                    if (undo?.Caret != step.Undone || redo?.Caret != step.Redone || undo?.SelectedFrom != step.SelectedFrom || redo?.SelectedFrom != (step.Undone == step.Redone ? step.SelectedFrom : null))
                        wrong.Add($"{step.What}: undo {undo?.SelectedFrom}-{undo?.Caret}, redo {redo?.SelectedFrom}-{redo?.Caret}");
                }
                finally { document.Dispose(); }
            }
            TestReport.Check(wrong.Count == 0, $"the caret after an undo and a redo of {steps.Length} steps ({where}) {string.Join("; ", wrong)}");
        }
    }

    /// <summary>Several steps as one report: together where they touch or keep the count, apart where they do not.</summary>
    private static void RunComposed()
    {
        static string Of(params DocxBlocksChange[] steps)
        {
            var changes = new List<DocxBlocksChange>();
            foreach (DocxBlocksChange step in steps) DocxBlocksChange.Add(changes, step);
            return string.Join(" ", changes.Select(c => $"{c.First}-{c.OldLast}>{c.NewLast}{(c.RenumbersFrom is { } from ? "+" + from : "")}{(c.ChangedBlocks is { } blocks ? $"[{string.Join(",", blocks)}]" : "")}"));
        }
        TestReport.Check(Of(new(5, 5, 5), new(90, 91, 91), new(6, 6, 6)) == "5-91>91[5,6,90,91]", "steps in place: one change, only their blocks");
        TestReport.Check(Of(new(5, 6, 5), new(5, 5, 6)) == "5-6>6", "an Enter undone and made again: its two blocks");
        TestReport.Check(Of(new(5, 6, 5), new(4, 5, 4)) == "4-6>4", "two Enters one after the other: three blocks are one");
        TestReport.Check(Of(new(5, 5, 9), new(7, 20, 8)) == "5-16>8", "one over the other's end: up to where the second reached, by the first numbering");
        TestReport.Check(Of(new(5, 5, 5) { RenumbersFrom = 6 }, new(90, 90, 90) { RenumbersFrom = 91 }) == "5-90>90+6[5,5,90,90]", "two footnotes: the numbers from the first one on");
        TestReport.Check(Of(new(5, 5, 5) { RenumbersFrom = 6 }, new(4, 5, 4)) == "4-5>4+5", "the numbers from there on follow the blocks");
        DocxBlocksChange Listed(int first, int oldLast, int newLast, params DocxListRenumbered[] lists) => new(first, oldLast, newLast) { Renumbered = lists };
        var together = new List<DocxBlocksChange>();
        foreach (DocxBlocksChange step in new[] { Listed(5, 5, 5, new DocxListRenumbered(1, 1, 6, 50)), Listed(4, 5, 4, new DocxListRenumbered(1, 4, 5, 20), new DocxListRenumbered(2, 1, 5, 30)) }) DocxBlocksChange.Add(together, step);
        TestReport.Check(string.Join(" ", together) == "4-5>4 read list 1 levels 5 5..49 list 2 levels 1 5..30".Replace("4 read", "4 cells? read"), $"a list told twice: once, both levels, its end moved by the blocks taken out ({string.Join(" ", together)})");
        TestReport.Check(Of(new(5, 6, 5), new(200, 201, 200)) == "5-6>5 200-201>200", "far from each other: told apart, in order");
    }

    private const int Plain = 40, PlainText = 24, Symbol = 26, Counter = 27, CounterAt = 7, TextField = 46, TextFieldCell = 66, Item = 43, Note = 45, DropCap = 49, Bordered = 51, Listed = 61, SectionEnd = 133;

    /// <summary>
    /// Random edits of every kind, undone and redone one or several steps at once, over saves (the document held or over its file): the
    /// blocks outside the told ranges draw as before, moved by what was told.
    /// </summary>
    private static void RunRandom(int seed, int steps, bool contextual = false)
    {
        string path = WriteDocument($"undo-range-random-{seed}-v2.docx", 160, contextual);
        string journals = Fresh("undo-range-random-journals");
        Random random = new(seed), stepRandom = new(seed + 1);
        int severalPlaces = 0;
        bool big = true;
        int undos = 0, wide = 0, saves = 0, carried = 0, needlesslyWide = 0, needlesslyWhole = 0;
        var wholeNames = new SortedDictionary<string, int>();
        var kinds = new SortedDictionary<string, int>();
        string? wrong = null;
        DocxWindowedDocument document = Opened(path, big, journals, null);
        try
        {
            for (int i = 0; i < steps && wrong is null; i++)
            {
                int choice = random.Next(10);
                if (choice < 5)
                {
                    int block = random.Next(document.BlockCount), end = Math.Min(document.BlockCount - 1, block + random.Next(5));
                    DocxParagraphEdit edit = RandomEdit(random, block, end, i);
                    WordDocumentBlockHtml[] drawnBefore = Drawn(document);
                    if (stepRandom.Next(4) == 0)
                    {
                        // one step over several places
                        var places = new List<(int First, int Last, string Xml)>();
                        for (int at = stepRandom.Next(40); at < document.BlockCount - 3 && places.Count < 4; at += 1 + stepRandom.Next(60))
                        {
                            int last = at + stepRandom.Next(3);
                            if (!Enumerable.Range(at, last - at + 1).Any(one => document.BlockXml(one).Contains("sectPr")))
                                places.Add((at, last, string.Concat(Enumerable.Range(0, 1 + stepRandom.Next(3)).Select(_ => StepBlock(stepRandom, i)))));
                            at = last;
                        }
                        if (places.Count < 2 || !document.ApplyStepForTest(places[0].First, places)) continue;
                        if (Difference(Followed(drawnBefore, document.ToldByStepForTest), Drawn(document)) is { } differs) { wrong = $"step {i}, places {string.Join(" ", places)}: {differs}; told {string.Join(" ", document.ToldByStepForTest)}"; break; }
                        if (!document.LiveIndexMatchesFreshScan(out string problem)) { wrong = $"step {i}, places {string.Join(" ", places)}: {problem}"; break; }
                        severalPlaces++;
                        continue;
                    }
                    try
                    {
                        DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
                        if (Difference(Followed(drawnBefore, outcome.Told), Drawn(document)) is { } untold) { wrong = $"step {i}, {edit.GetType().Name} at {block}: {untold}; told {string.Join(" ", outcome.Told)}"; break; }
                        if (outcome.Changed) kinds[edit.GetType().Name] = kinds.TryGetValue(edit.GetType().Name, out int n) ? n + 1 : 1;
                    }
                    catch (Exception exception) when (exception is DocxEditRefusedException or ArgumentException or DocxPlaceOutsideParagraphException) { }      // that edit does not fit that block
                    continue;
                }
                if (choice == 9 && document.HasEdits)
                {
                    document.SaveEdits();
                    DocxEditHistory? history = document.TakeEditHistory();
                    document.Dispose();
                    document = Opened(path, big = random.Next(3) > 0, journals, history);
                    saves++;
                    if (history is not null) carried++;
                    continue;
                }
                bool undo = choice < 8;
                int count = random.Next(3) == 0 ? 1 + random.Next(5) : 1;
                if (undo ? !document.CanUndo : !document.CanRedo) continue;
                if (!document.EstimatedTextLengths().SequenceEqual(Enumerable.Range(0, document.BlockCount).Select(document.EstimatedTextLength)))
                { wrong = $"step {i}: the text lengths asked for together are not those asked for one by one"; break; }
                string names = string.Join(", ", (undo ? document.EditSteps(count).Undo : document.EditSteps(count).Redo).Select(step => step.Kind));
                WordDocumentBlockHtml[] before = Drawn(document);
                DocxUndoneChange? together = null;
                for (int step = 0; step < count; step++)
                {
                    int? done = undo ? document.Undo(out DocxUndoneChange? change) : document.Redo(out change);
                    if (done is null != change is null) wrong = "a step made tells no change, or none made tells one";
                    if (change is null) break;
                    together = together?.Then(change) ?? change;
                }
                List<DocxBlocksChange> changes = [.. together?.Blocks ?? []];
                WordDocumentBlockHtml[] after = Drawn(document);
                undos++;
                WordDocumentBlockHtml?[] expected = Followed(before, changes);
                // told whole, and only a few blocks draw otherwise
                if (changes.Any(change => change.IsWhole) && before.Length == after.Length && before.Zip(after).Count(pair => Text(pair.First) != Text(pair.Second)) is var differing and <= 3)
                {
                    needlesslyWhole++;
                    wholeNames[names] = wholeNames.TryGetValue(names, out int n) ? n + 1 : 1;
                }
                if (changes.Any(change => change.IsWhole || change.Renumbered is not null || change.NotesFrom is not null || change.Counted is not null || change.RenumbersFrom is not null))
                {
                    wide++;
                    if (Followed(before, changes.Select(change => change with { Renumbered = null, NotesFrom = null, Counted = null, RenumbersFrom = null, IsWhole = false }).ToList()) is var narrow
                        && !changes.Any(change => change.IsWhole) && narrow.Length == after.Length && narrow.Zip(after).All(pair => pair.First is not { } kept || Text(kept) == Text(pair.Second))) needlesslyWide++;
                }
                wrong ??= Difference(expected, after);
                if (wrong is not null) wrong = $"step {i}, {(undo ? "undo" : "redo")} of {names}: {wrong}; told {string.Join(" ", changes)}";
            }
        }
        finally { document.Dispose(); }
        Console.WriteLine($"   seed {seed}: {undos} undos / redos, {wide} told as reaching past their range ({needlesslyWide} where nothing did), {needlesslyWhole} told whole where three blocks at most changed ({string.Join(", ", wholeNames.Select(name => $"{name.Key} {name.Value}"))}), {carried} of {saves} saves carried the history; edits {string.Join(", ", kinds.Select(kind => $"{kind.Key} {kind.Value}"))}");
        TestReport.Check(severalPlaces > steps / 20, $"{severalPlaces} steps over several places among them");
        // told whole only where a style others are in or a section's note settings were undone too
        TestReport.Check(wholeNames.Keys.All(names => names.Split(new[] { ", " }, StringSplitOptions.None).Any(name => name is "Note" or "Other" || name == "Style" && kinds.ContainsKey(nameof(DocxParagraphUpdateStyle)))), $"no other step is told whole for a few blocks (seed {seed})");
        TestReport.Check(wrong is null && undos > steps / 6 && carried > 5, $"every block not told draws as before, after edits, undos and redos (seed {seed}) {wrong}");
    }

    /// <summary>The drawing as a page follows it: the told blocks unknown (null), the ones it reaches too (<see cref="DocxBlocksChange.Reaches"/>), the blocks after them moved.</summary>
    internal static WordDocumentBlockHtml?[] Followed(IEnumerable<WordDocumentBlockHtml?> before, IReadOnlyList<DocxBlocksChange> changes)
    {
        List<WordDocumentBlockHtml?> blocks = before.ToList();
        foreach (DocxBlocksChange change in changes)
        {
            if (change.First < 0 || change.OldLast < change.First || change.NewLast < change.First || change.OldLast >= blocks.Count) return [new WordDocumentBlockHtml(0, WordDocumentBlockKind.Paragraph, $"the range {change} is not in the document's {blocks.Count} blocks", [])];
            if (change.ChangedBlocks is { } pairs)
                for (int k = 0; k < pairs.Length; k += 2) for (int block = pairs[k]; block <= pairs[k + 1]; block++) blocks[block] = null;
            else
            {
                blocks.RemoveRange(change.First, change.OldLast - change.First + 1);
                blocks.InsertRange(change.First, new WordDocumentBlockHtml?[change.NewLast - change.First + 1]);
            }
            for (int block = 0; block < blocks.Count; block++) if (blocks[block] is { } drawn && change.Reaches(block, drawn)) blocks[block] = null;
        }
        return blocks.ToArray();
    }

    internal static string? Difference(WordDocumentBlockHtml?[] expected, WordDocumentBlockHtml[] actual)
    {
        if (expected.Length != actual.Length) return $"{actual.Length} blocks, {expected.Length} by what was told ({expected.FirstOrDefault(one => one is not null)?.Html})";
        for (int block = 0; block < actual.Length; block++)
            if (expected[block] is { } known && Text(known) != Text(actual[block])) return $"block {block} of {actual.Length} changed untold: {Text(known)} -> {Text(actual[block])}";
        return null;
    }

    internal static WordDocumentBlockHtml[] Drawn(DocxWindowedDocument document) => document.RenderBlocks(0, document.BlockCount).ToArray();

    internal static string Text(WordDocumentBlockHtml block) => block.Html + string.Concat(block.Notes.Select(note => $"|{note.Number} {note.Label} {note.Html}"));

    private static string StepBlock(Random random, int step) => random.Next(5) switch
    {
        0 => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{random.Next(2)}\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>item of step {step}</w:t></w:r></w:p>",
        1 => $"<w:p><w:pPr><w:pStyle w:val=\"ListParagraph\"/></w:pPr><w:r><w:t>styled {step}</w:t></w:r></w:p>",
        2 => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell {step}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        _ => $"<w:p><w:r><w:t>text of step {step}</w:t></w:r></w:p>",
    };

    private static DocxParagraphEdit RandomEdit(Random random, int block, int end, int step) => random.Next(26) switch
    {
        0 or 1 => new DocxParagraphReplaceText(0, 0, $"typed {step} "),
        2 or 3 => new DocxParagraphSplit(0, random.Next(4)),
        4 => new DocxParagraphJoinNext(),
        5 or 6 => new DocxParagraphReplaceRange(1, end, 1, Enumerable.Range(0, 1 + random.Next(6)).Select(line => $"line {step}.{line}").ToArray()),
        7 => new DocxParagraphFormatRange(0, end, 3, new DocxRunFormat(Bold: random.Next(2) == 0)),
        8 => new DocxParagraphSetStyle(end, random.Next(2) == 0 ? "heading 1" : null),
        9 or 10 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { List = random.Next(3) == 0 ? "none" : "number:decimal:%1." }),
        11 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { IndentSteps = 1 }),
        12 or 13 => new DocxParagraphInsertNote(1, random.Next(3) == 0 ? WordDocumentNoteKind.Endnote : WordDocumentNoteKind.Footnote),
        14 => new DocxParagraphDeleteNote(0),
        15 => new DocxParagraphSetNoteText(0, [$"note text {step}"]),
        16 => new DocxInsertTable(1, 2, 2),
        17 => new DocxTableEdit(0, 0, random.Next(2) == 0 ? DocxTableCommand.DeleteTable : DocxTableCommand.InsertRowBelow),
        18 => new DocxParagraphSort(end),
        19 => new DocxParagraphReplacePlain(0, Math.Max(block, end), 3, new DocxPlainFind(step % 2 == 0 ? "paragraph" : "D", false, false), new DocxReplaceText("word", false, false)),
        20 => new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", random.Next(2) == 0 ? "upperRoman" : "decimal", 1 + random.Next(3), WordDocumentNoteRestart.Continuous),
        21 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { Borders = random.Next(2) == 0 ? "none" : "top+,bottom+,left+,right+" }),
        22 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { SpaceAfter = 20 * random.Next(20) }),
        23 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { Alignment = random.Next(2) == 0 ? "center" : "right" }),
        24 => new DocxParagraphSetStyle(end, "List Paragraph"),
        _ => new DocxParagraphUpdateStyle(end, "heading 1", 0, 2, null, new DocxRunFormat(Italic: random.Next(2) == 0)),
    };

    internal static DocxWindowedDocument Opened(string path, bool big, string journals, DocxEditHistory? history)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "package-save", "undo-range-index") });
        if (history is not null) document.AdoptEditHistory(history);
        document.ScanAhead(int.MaxValue);
        document.AttachJournal(journals);
        return document;
    }

    internal static string Fresh(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save", name);
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        return folder;
    }

    /// <summary>Paragraphs with lists, footnotes, headings, counted fields, tables and three sections among them, by a pattern of ten.</summary>
    /// <param name="contextual">Many with contextual spacing and unlike spaces, in three styles or none named, with bookmarks and content controls between them, in a document that adds two spaces up.</param>
    internal static string WriteDocument(string name, int paragraphs, bool contextual = false)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + text);
        }
        const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.", relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        string[] parts = contextual ? ["styles", "numbering", "footnotes", "endnotes", "settings"] : ["styles", "numbering", "footnotes", "endnotes"];
        if (contextual) Entry("word/settings.xml", $"<w:settings {W}><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>");
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
              + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/>" + string.Concat(parts.Select(part => $"<Override PartName=\"/word/{part}.xml\" ContentType=\"{types}{part}+xml\"/>")) + "</Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + string.Concat(parts.Select((part, i) => $"<Relationship Id=\"rId{i + 1}\" Type=\"{relations}{part}\" Target=\"{part}.xml\"/>")) + "</Relationships>");
        Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"ListParagraph\"><w:name w:val=\"List Paragraph\"/><w:pPr><w:spacing w:before=\"200\" w:after=\"200\"/><w:contextualSpacing/></w:pPr></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:type=\"paragraph\" w:styleId=\"Listed\"><w:name w:val=\"Listed\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style></w:styles>");
        Entry("word/numbering.xml", $"<w:numbering {W}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%2)\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
        var body = new System.Text.StringBuilder($"<w:document {W}><w:body>");
        static string Contextual(int i)
        {
            string Spaced(int at) => $"<w:p><w:pPr>{(at % 4) switch { 0 => "", 1 => "<w:pStyle w:val=\"Normal\"/>", _ => "<w:pStyle w:val=\"ListParagraph\"/>" }}<w:spacing w:before=\"{at % 5 * 40}\" w:after=\"{at % 3 * 100}\"/>{(at % 7 < 5 ? "<w:contextualSpacing/>" : "<w:contextualSpacing w:val=\"0\"/>")}</w:pPr><w:r><w:t>paragraph {at} of the text</w:t></w:r></w:p>";
            string bookmark = i % 3 == 0 ? $"<w:bookmarkStart w:id=\"{5000 + i}\" w:name=\"b{i}\"/><w:bookmarkEnd w:id=\"{5000 + i}\"/>" : "";
            return bookmark + (i % 5 == 4 ? $"<w:sdt><w:sdtPr/><w:sdtContent>{Spaced(i)}{bookmark.Replace("50", "60").Replace("\"b", "\"c")}{Spaced(i / 2)}</w:sdtContent></w:sdt>" : Spaced(i / 3));
        }
        var notes = new System.Text.StringBuilder($"<w:footnotes {W}><w:footnote w:type=\"separator\" w:id=\"-1\"><w:p/></w:footnote>");
        const string ofText = "<w:r><w:t>ab</w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> ADDIN Cited </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>cdef</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        for (int i = 0, id = 1; i < paragraphs; i++)
        {
            string text = $"<w:r><w:t>paragraph {i} of the text</w:t></w:r>";
            string section = i == paragraphs / 3 || i == paragraphs * 2 / 3 ? "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr>" : "";
            body.Append(section.Length > 0 ? $"<w:p><w:pPr>{section}</w:pPr>{text}</w:p>" : (i % 10) switch
            {
                < 7 when contextual && i % 7 != 6 => Contextual(i),
                // drawn by what is beside them: a deleted mark, a drop cap, one border round two, automatic and contextual spacing
                _ when i % 60 == 29 => $"<w:p><w:pPr><w:rPr><w:del w:id=\"{900 + i}\" w:author=\"a\"/></w:rPr></w:pPr>{text}</w:p>",
                _ when i % 60 == 49 => $"<w:p><w:pPr><w:framePr w:dropCap=\"drop\" w:lines=\"3\" w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"text\"/></w:pPr><w:r><w:t>D</w:t></w:r></w:p>",
                _ when i == Symbol => $"<w:p><w:r><w:t>paragraph</w:t></w:r><w:r><w:sym w:font=\"Wingdings\" w:char=\"F04A\"/></w:r><w:r><w:t xml:space=\"preserve\"> {i} of the text</w:t></w:r></w:p>",
                _ when i == TextField => $"<w:p>{ofText}<w:r><w:t>gh</w:t></w:r></w:p>",
                _ when i == TextFieldCell => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p><w:p>{ofText}</w:p></w:tc></w:tr></w:tbl>",
                _ when i == Listed => $"<w:p><w:pPr><w:pStyle w:val=\"Listed\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>{text}</w:p>",
                0 or 1 when i % 20 is 10 or 11 => $"<w:p><w:pPr><w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/></w:pBdr></w:pPr>{text}</w:p>",
                6 when i % 20 == 16 => $"<w:p><w:pPr><w:spacing w:before=\"100\" w:beforeAutospacing=\"1\" w:after=\"100\" w:afterAutospacing=\"1\"/></w:pPr>{text}</w:p>",
                9 or 0 when i % 20 is 19 or 0 && i != 40 => $"<w:p><w:pPr><w:pStyle w:val=\"ListParagraph\"/></w:pPr>{text}</w:p>",
                2 => $"<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>{text}</w:p>",
                3 or 4 => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{i % 10 - 3}\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>{text}</w:p>",
                5 => $"<w:p>{text}<w:r><w:footnoteReference w:id=\"{id}\"/></w:r></w:p>",
                7 when i % 20 == 7 => $"<w:p><w:r><w:t>Figure </w:t></w:r><w:fldSimple w:instr=\" SEQ Figure \"><w:r><w:t>{i}</w:t></w:r></w:fldSimple></w:p>",
                8 when i % 30 == 8 => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:p>{text}</w:p></w:tc><w:tc><w:p>{text}</w:p></w:tc></w:tr></w:tbl>",
                _ => $"<w:p>{text}</w:p>",
            });
            if (section.Length == 0 && i % 10 == 5) notes.Append($"<w:footnote w:id=\"{id++}\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> note of paragraph {i}</w:t></w:r></w:p></w:footnote>");
        }
        Entry("word/document.xml", body.Append("<w:p><w:r><w:t>the end</w:t></w:r></w:p><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:body></w:document>").ToString());
        Entry("word/footnotes.xml", notes.Append("</w:footnotes>").ToString());
        Entry("word/endnotes.xml", $"<w:endnotes {W}><w:endnote w:type=\"separator\" w:id=\"-1\"><w:p/></w:endnote></w:endnotes>");
        return path;
    }
}
