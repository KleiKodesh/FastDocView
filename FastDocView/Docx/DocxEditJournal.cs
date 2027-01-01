using System.Security.Cryptography;
using System.Text;

namespace FastDocView.Docx;

/// <summary>What <see cref="DocxEditJournal.Open"/> found for the document.</summary>
public enum DocxEditJournalState : byte
{
    /// <summary>No journal, or an empty one: nothing to recover.</summary>
    Empty,
    /// <summary>Records of unsaved edits made on this very version of the document: they are replayed.</summary>
    Recoverable,
    /// <summary>
    /// Records of unsaved edits made on another version of the document (it changed outside, or a save swapped
    /// the file in just before a crash). They are not replayed: positions may no longer match. The host tells or asks the
    /// user and calls <see cref="DocxEditJournal.Discard"/>, or leaves the journal for later. (VS Code keeps to the file
    /// too when a backup cannot be read, and deletes nothing then: workingCopyBackupService.ts resolve returns undefined.)
    /// </summary>
    ChangedOutside,
    /// <summary>
    /// Records of unsaved edits by an app version with another <c>FormatVersion</c>: that journal was put beside, under a name of its version, and an
    /// empty one is attached. A version that can read it takes it up again while the document is still the one it was made on. One is kept a
    /// version: the next of that version replaces one whose document has changed since. They go when the document is deleted (<see cref="DocxEditJournal.Discard"/>).
    /// </summary>
    OtherVersionKept,
}

/// <summary>One journal record: an edit, an undo or a redo, in the order they were made.</summary>
public abstract record DocxEditJournalRecord;
public sealed record DocxEditJournalEdit(int BlockIndex, DocxRunEdit Edit) : DocxEditJournalRecord;
public sealed record DocxEditJournalParagraph(int BlockIndex, DocxParagraphEdit Edit) : DocxEditJournalRecord;
public sealed record DocxEditJournalUndo : DocxEditJournalRecord;
public sealed record DocxEditJournalRedo : DocxEditJournalRecord;
/// <summary>
/// A big document's run edits, held as block overlays, taken into its edited body (one undo step a block, in block order):
/// logged where it happened, so a replay takes them over at the same point and builds the same undo history.
/// </summary>
public sealed record DocxEditJournalOverlaysTaken : DocxEditJournalRecord;

/// <summary>
/// An undo or redo of a small document's held body, as the change it made: bytes [<paramref name="Start"/>,
/// <paramref name="Start"/> + <paramref name="RemovedLength"/>) became <paramref name="Inserted"/>. Replayed exactly,
/// whatever undo history the replaying copy has (an undo may go back past a save, whose copy has no such history).
/// </summary>
/// <paramref name="Note"/>: the note content the change set with it (a note made or its text edited), else null.
/// <paramref name="Parts"/>: how many <see cref="DocxEditJournalBodyChangePart"/> records follow with the rest of the inserted
/// bytes (a change larger than one part is written a part at a time, never as one array or one record).
public sealed record DocxEditJournalBodyChange(int Start, int RemovedLength, byte[] Inserted, int CaretBlock, DocxEditJournalNote? Note = null, int Parts = 0, DocxEditJournalStyle[]? Styles = null) : DocxEditJournalRecord;

/// <summary>More of a <see cref="DocxEditJournalBodyChange"/>'s inserted bytes, in order.</summary>
public sealed record DocxEditJournalBodyChangePart(byte[] Bytes) : DocxEditJournalRecord;

/// <summary>
/// Notes a <see cref="DocxEditJournalBodyChange"/> after it brings references of, as they are held: one deleted before a save is in the
/// history alone, not in the saved file a replay starts from. No change of its own: nothing to undo.
/// </summary>
public sealed record DocxEditJournalNotesHeld(DocxEditJournalNote[] Notes) : DocxEditJournalRecord;
/// <summary>A step of several changes: the next <paramref name="Changes"/> changes (each a <see cref="DocxEditJournalBodyChange"/> with its parts,
/// or a <see cref="DocxEditJournalPartsChange"/>) are one undo step, replayed whole or not at all.</summary>
internal sealed record DocxEditJournalStep(int Changes, DocxEditJournalStepKind Kind) : DocxEditJournalRecord;

/// <summary>What a <see cref="DocxEditJournalStep"/> was: a step made (it clears redo), or the undo / redo of one from before the journal.</summary>
internal enum DocxEditJournalStepKind : byte { Made, Undone, Redone }

/// <summary>Parts and elements outside the body as an undo or redo set them.</summary>
internal sealed record DocxEditJournalPartsChange(DocxLiveBody.PartChange[] Changes, int CaretBlock) : DocxEditJournalRecord;

/// <summary>A setting set with no undo step (null: taken out).</summary>
internal sealed record DocxEditJournalSettingOutsideUndo(string Name, string? Xml) : DocxEditJournalRecord;

/// <summary>Parts and elements the history before this journal holds and the file does not tell; the journal's first record.</summary>
internal sealed record DocxEditJournalPartsHeld(IReadOnlyList<(DocxPartKey Key, DocxLiveBody.HeldPart Part)> Parts) : DocxEditJournalRecord;

/// <summary>A style as a change set it: its w:style XML (null: deleted).</summary>
public sealed record DocxEditJournalStyle(string Id, string? Xml);

/// <summary>A note's XML as a body change set it (<paramref name="Xml"/> null: no longer held, the note as its part has it).</summary>
public sealed record DocxEditJournalNote(WordDocumentNoteKind Kind, int Id, string? Xml);

/// <summary>
/// Crash recovery for unsaved edits (docs/EDITING-PLAN.md, step 3): an append-only log of the edit actions, one
/// file per document in a folder the host chooses (the app: beside itself), named by a SHA-256 of the document's
/// full path. The design follows SQLite's write-ahead log (sqlite.org/walformat.html): a header with a random
/// salt and the document's fingerprint (size, last-write time); each record carries its length, a sequence
/// number, the salt and a CRC-32, and replay stops at the first record that does not check - a torn write at
/// the end is cut off, and records left from before a reset (old salt) never validate.
///
/// Records go to the OS as they are appended (an app crash loses nothing); <see cref="FlushToDisk"/> also
/// survives power loss and is meant for idle moments. After a save <see cref="Reset"/> starts a new journal for
/// the saved file. Pure managed, stream based; no file is created until the first record.
/// </summary>
public sealed partial class DocxEditJournal : IDisposable
{
    private static readonly byte[] Magic = Encoding.ASCII.GetBytes("FDVJRNL1");
    /// <summary>
    /// RULE: raised by every change to what an edit writes or to how a paragraph's places are counted, not only to the records' format.
    /// A replay makes the recorded edits again by the rules of the version that runs, while undo and redo are recorded as byte
    /// offsets of the body (<see cref="DocxEditJournalBodyChange"/>): with other bytes under them they would land at other places.
    /// Another version's journal is never replayed, nor deleted unsaid (<see cref="DocxEditJournalState.OtherVersionKept"/>): whatever follows its
    /// header counts as edits, as its records may be laid out otherwise. The header's layout alone stays as it is, so any version's can be told.
    /// 5: paragraph marks, styles and clearing as Word's (docs/EDIT-FIDELITY.md), fields in notes edited; a new note's id recorded.
    /// 6: letters of the other direction in runs of their own, a new table's cells like the place's paragraph and its widths, deleted columns' room to their neighbours, the look of text typed over,
    /// a deleted style's look, a look typed at a paragraph's end put on its mark, Enter with a look chosen at the caret, built-in styles as Word writes them, a place behind a note's mark.
    /// 7: a deletion takes the pictures, symbols, content controls and whole bookmarks in its range; a range that starts or ends in a table changes its own rows only.
    /// 8: a field in a paragraph of the body or a cell counts in its text (DocxNoteFields), and is edited.
    /// 9: an edit of a selection says so (<see cref="ParagraphOfSelection"/>). 10: both. 11: a place inside a character of two units is refused.
    /// 12: changes at places are made in content controls too, and those in a locked one are left out.
    /// 13: text put in stands in runs of its own directions as Word writes them (<see cref="DocxTextDirection"/>).
    /// 15: steps over several places and the parts beside the body (<see cref="DocxEditJournalStep"/>).
    /// 16: Enter at a paragraph's end in a header or a note gives its style's next style; a format from a table's last cell on past the table takes that cell's mark.
    /// 17: lists and the other paragraph formats in cells and content controls; a new list goes on with the item above over empty paragraphs and cells.
    /// 19: a selection of cells: every cell of it whole, and the end it was moved to (<see cref="ParagraphPointIsStart"/>).
    /// 20: an edit says on which side of the pictures, symbols, note marks and content controls at its place it is (<see cref="DocxParagraphEdit.PlacesBefore"/>), one count for all.
    /// 21: a pasted run's two sets of letters apart (<see cref="DocxRunFormat.SetsApart"/>); each look of a paste written once, with its first run.
    /// Another version's journal is kept beside (an application up to version 5 deletes one that is not its own).
    /// </summary>
    private const ushort FormatVersion = 21;
    private const string FileExtension = ".journal";
    private const int MaxRecordLength = 64 << 20;

    private const byte KindEdit = 1, KindUndo = 2, KindRedo = 3, KindParagraph = 4, KindBodyChange = 5, KindBodyAndNoteChange = 6, KindOverlaysTaken = 7, KindBodyChangeInParts = 8, KindBodyChangePart = 9, KindBodyChangeWithStyles = 10, KindStep = 11, KindPartsChange = 12, KindSettingOutsideUndo = 13, KindPartsHeld = 14, KindNotesHeld = 15;
    private const byte ParagraphSplit = 1, ParagraphJoinNext = 2, ParagraphReplaceText = 3, ParagraphReplaceTextContinuingStep = 4, ParagraphReplaceRange = 5, ParagraphFormatRange = 6, ParagraphSetStyle = 7, /* 8: a replace of before 2026-12-15 */ ParagraphInsertNote = 9, ParagraphSetNoteText = 10, ParagraphDeleteNote = 11, ParagraphFormatRangeResetting = 12, ParagraphReplaceTextClearingFormat = 13, ParagraphReplaceRangeFormatted = 14, ParagraphReplaceRangeFormattedWithLists = 15, ParagraphReplaceTextFormatted = 16, ParagraphInsertEndnote = 17, ParagraphSetNoteProperties = 18, ParagraphSetFormat = 19, ParagraphSort = 20, ParagraphInsertTable = 21, ParagraphTableEdit = 22, ParagraphSetStyleInRange = 23, ParagraphSetFormatInRange = 24, ParagraphReplaceSpans = 25, ParagraphSplitCell = 26, ParagraphCreateStyle = 40, ParagraphUpdateStyle = 41, RenameStyle = 42, DeleteStyle = 43, ParagraphCreateStyleWithId = 44, ParagraphEditNote = 45, ParagraphReplaceEach = 46, ParagraphFormatRangeToDocumentEnd = 47, ParagraphEnter = 48, ParagraphAtPlaces = 53, ParagraphRemoveField = 54, ParagraphInsertField = 49, ParagraphEditHeaderFooter = 80, ParagraphSwitchHeaderFooter = 81, ParagraphPasteTable = 83, ParagraphPasteBlocks = 84;
    /// <summary>Before the edit's own type: <see cref="DocxParagraphEdit.OfSelection"/>.</summary>
    private const byte ParagraphOfSelection = 55;
    /// <summary>Then: <see cref="DocxParagraphEdit.PointIsStart"/>.</summary>
    private const byte ParagraphPointIsStart = 82;
    /// <summary>Before the edit's own type too: <see cref="DocxParagraphEdit.TypedBefore"/>.</summary>
    private const byte ParagraphTypedOn = 60;
    /// <summary>A run format as a presence mask (bit per property) and the values present.</summary>
    private static void WriteRunFormat(BinaryWriter writer, DocxRunFormat format)
    {
        byte mask = (byte)((format.Bold is null ? 0 : 1) | (format.Italic is null ? 0 : 2) | (format.Underline is null ? 0 : 4)
                           | (format.Color is null ? 0 : 8) | (format.Highlight is null ? 0 : 16) | (format.FontSizeHalfPoints is null ? 0 : 32)
                           | (format.Clear ? 64 : 0));
        // bit 128: a second mask for the properties added later (journals written before it read as they were)
        byte more = (byte)((format.UnderlineStyle is null ? 0 : 1) | (format.Strike is null ? 0 : 2) | (format.VertAlign is null ? 0 : 4)
                           | (format.FontName is null ? 0 : 8) | (format.ChangeCase is null ? 0 : 16) | (format.GrowSteps is null ? 0 : 32) | (format.SetsApart ? 64 : 0));
        writer.Write((byte)(mask | (more != 0 ? 128 : 0)));
        if (format.Bold is bool bold) writer.Write(bold);
        if (format.Italic is bool italic) writer.Write(italic);
        if (format.Underline is bool underline) writer.Write(underline);
        if (format.Color is string color) writer.Write(color);
        if (format.Highlight is string highlight) writer.Write(highlight);
        if (format.FontSizeHalfPoints is int size) writer.Write(size);
        if (more == 0) return;
        writer.Write(more);
        if (format.UnderlineStyle is string underlineStyle) writer.Write(underlineStyle);
        if (format.Strike is bool strike) writer.Write(strike);
        if (format.VertAlign is string vertAlign) writer.Write(vertAlign);
        if (format.FontName is string font) writer.Write(font);
        if (format.ChangeCase is string changeCase) writer.Write(changeCase);
        if (format.GrowSteps is int steps) { writer.Write(steps); writer.Write(format.GrowBaseHalfPoints); }
        if (!format.SetsApart) return;
        writer.Write((byte)((format.BidiBold is null ? 0 : 1) | (format.BidiItalic is null ? 0 : 2) | (format.BidiFontSizeHalfPoints is null ? 0 : 4) | (format.BidiFontName is null ? 0 : 8)));
        if (format.BidiBold is bool bidiBold) writer.Write(bidiBold);
        if (format.BidiItalic is bool bidiItalic) writer.Write(bidiItalic);
        if (format.BidiFontSizeHalfPoints is int bidiSize) writer.Write(bidiSize);
        if (format.BidiFontName is string bidiFont) writer.Write(bidiFont);
    }

    /// <summary>Which sides of what has no length an edit's ends are on: of a format bit 1 told of its start, 2 past it, 4 and 8 of its end; 16 and 32: <see cref="DocxParagraphEdit.PlacesBefore"/> and <see cref="DocxParagraphEdit.EndPlacesBefore"/> follow.</summary>
    private static byte SidesOf(DocxParagraphEdit edit) => (byte)((edit.PlacesBefore is null ? 0 : 16) | (edit.EndPlacesBefore is null ? 0 : 32)
        | (edit is not DocxParagraphFormatRange format ? 0 : (format.StartsPastNested is { } start ? start ? 3 : 1 : 0) | (format.EndsPastNested is { } end ? end ? 12 : 4 : 0)));

    private static DocxParagraphFormatRange ReadFormatToDocumentEnd(BinaryReader reader)
    {
        (int offset, int endBlock, int endOffset) = (reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32());
        bool resets = reader.ReadBoolean();
        return new DocxParagraphFormatRange(offset, endBlock, endOffset, ReadRunFormat(reader), resets, ToDocumentEnd: true);
    }

    private static DocxRunFormat ReadRunFormat(BinaryReader reader)
    {
        byte mask = reader.ReadByte();
        var format = new DocxRunFormat(
            (mask & 1) != 0 ? reader.ReadBoolean() : null,
            (mask & 2) != 0 ? reader.ReadBoolean() : null,
            (mask & 4) != 0 ? reader.ReadBoolean() : null,
            (mask & 8) != 0 ? reader.ReadString() : null,
            (mask & 16) != 0 ? reader.ReadString() : null,
            (mask & 32) != 0 ? reader.ReadInt32() : null,
            (mask & 64) != 0);
        if ((mask & 128) == 0) return format;
        byte more = reader.ReadByte();
        format = format with
        {
            UnderlineStyle = (more & 1) != 0 ? reader.ReadString() : null,
            Strike = (more & 2) != 0 ? reader.ReadBoolean() : null,
            VertAlign = (more & 4) != 0 ? reader.ReadString() : null,
            FontName = (more & 8) != 0 ? reader.ReadString() : null,
            ChangeCase = (more & 16) != 0 ? reader.ReadString() : null,
        };
        if ((more & 32) != 0) format = format with { GrowSteps = reader.ReadInt32(), GrowBaseHalfPoints = reader.ReadInt32() };
        if ((more & 64) == 0) return format;
        byte bidi = reader.ReadByte();
        return format with
        {
            SetsApart = true,
            BidiBold = (bidi & 1) != 0 ? reader.ReadBoolean() : null,
            BidiItalic = (bidi & 2) != 0 ? reader.ReadBoolean() : null,
            BidiFontSizeHalfPoints = (bidi & 4) != 0 ? reader.ReadInt32() : null,
            BidiFontName = (bidi & 8) != 0 ? reader.ReadString() : null,
        };
    }

    private static void WriteOptionalString(BinaryWriter writer, string? value)
    {
        writer.Write(value is not null);
        if (value is not null) writer.Write(value);
    }

    private static void WritePartKey(BinaryWriter writer, DocxPartKey key)
    {
        writer.Write(key.PartName); WriteOptionalString(writer, key.Element); WriteOptionalString(writer, key.Attribute); WriteOptionalString(writer, key.Value);
    }

    private static DocxPartKey ReadPartKey(BinaryReader reader) => new(reader.ReadString(), ReadOptionalString(reader), ReadOptionalString(reader), ReadOptionalString(reader));

    private static void WriteRegistration(BinaryWriter writer, DocxPartRegistration? registration)
    {
        writer.Write(registration is not null);
        if (registration is null) return;
        writer.Write(registration.RelationshipId); writer.Write(registration.RelationshipType); writer.Write(registration.Target);
        writer.Write(registration.ContentType); writer.Write(registration.OwnsRelationship);
    }

    private static DocxPartRegistration? ReadRegistration(BinaryReader reader) =>
        reader.ReadBoolean() ? new(reader.ReadString(), reader.ReadString(), reader.ReadString(), reader.ReadString(), reader.ReadBoolean()) : null;

    private static string? ReadOptionalString(BinaryReader reader) => reader.ReadBoolean() ? reader.ReadString() : null;

    /// <param name="withLists">The record holds each paragraph's list kind and level (written only when a pasted paragraph is a list item, so older readers keep reading pastes without lists).</param>
    private static DocxParagraphReplaceRangeFormatted ReadReplaceRangeFormatted(BinaryReader reader, bool withLists)
    {
        int offset = reader.ReadInt32(), endBlock = reader.ReadInt32(), endOffset = reader.ReadInt32(), count = reader.ReadInt32();
        if (count < 1 || count > MaxRecordLength) throw new InvalidDataException($"Bad pasted paragraph count {count}.");
        var paragraphs = new DocxPastedParagraph[count];
        var looks = new List<DocxRunFormat>();
        for (int i = 0; i < count; i++) paragraphs[i] = ReadPastedParagraph(reader, withLists, looks);
        return new DocxParagraphReplaceRangeFormatted(offset, endBlock, endOffset, paragraphs);
    }

    /// <param name="looks">The looks of the paste's runs written so far, by their numbers from 1 (a paste has many runs, few looks): a new one stands after its number, 0 is none.</param>
    private static void WritePastedParagraph(BinaryWriter writer, DocxPastedParagraph paragraph, bool withLists, Dictionary<DocxRunFormat, int> looks)
    {
        WriteOptionalString(writer, paragraph.StyleName);
        WriteOptionalString(writer, paragraph.StyleDefinition);
        if (withLists)
        {
            WriteOptionalString(writer, paragraph.ListKind);
            writer.Write(paragraph.ListLevel);
        }
        writer.Write(paragraph.Runs.Length);
        foreach (DocxPastedRun run in paragraph.Runs)
        {
            writer.Write(run.Text);
            if (run.Format is not { } format) { writer.Write(0); continue; }
            bool isNew = !looks.TryGetValue(format, out int look);
            if (isNew) looks[format] = look = looks.Count + 1;
            writer.Write(look);
            if (isNew) WriteRunFormat(writer, format);
        }
    }

    private static DocxPastedParagraph ReadPastedParagraph(BinaryReader reader, bool withLists, List<DocxRunFormat> looks)
    {
        string? styleName = ReadOptionalString(reader), styleDefinition = ReadOptionalString(reader), listKind = withLists ? ReadOptionalString(reader) : null;
        int listLevel = withLists ? reader.ReadInt32() : 0;
        var runs = new DocxPastedRun[ReadPastedCount(reader)];
        for (int i = 0; i < runs.Length; i++)
        {
            string text = reader.ReadString();
            int look = reader.ReadInt32();
            if (look < 0 || look > looks.Count + 1) throw new InvalidDataException($"Bad look {look} in a paste.");
            if (look == looks.Count + 1) looks.Add(ReadRunFormat(reader));
            runs[i] = new DocxPastedRun(text, look == 0 ? null : looks[look - 1]);
        }
        return new DocxPastedParagraph(runs, styleName, styleDefinition, listKind, listLevel);
    }

    /// <summary>A count of a paste's record: what follows holds a byte at least for each.</summary>
    private static int ReadPastedCount(BinaryReader reader)
    {
        int count = reader.ReadInt32();
        return count >= 0 && count <= reader.BaseStream.Length - reader.BaseStream.Position ? count : throw new InvalidDataException($"Bad count {count} in a paste.");
    }

    private static void WritePastedTable(BinaryWriter writer, DocxPastedTable table, Dictionary<DocxRunFormat, int> looks)
    {
        WriteOptionalString(writer, table.Properties);
        writer.Write(table.Widths?.Length ?? 0);
        foreach (int width in table.Widths ?? []) writer.Write(width);
        writer.Write(table.Styles?.Length ?? 0);
        foreach (string style in table.Styles ?? []) writer.Write(style);
        writer.Write(table.Rows.Length);
        foreach (DocxPastedRow row in table.Rows)
        {
            writer.Write(row.Before); WriteOptionalString(writer, row.Properties); writer.Write(row.Cells.Length);
            foreach (DocxPastedCell cell in row.Cells)
            {
                writer.Write(cell.Span); writer.Write(cell.IsCovered); WriteOptionalString(writer, cell.Properties);
                WritePastedBlocks(writer, cell.Content, looks);
            }
        }
    }

    private static void WritePastedBlocks(BinaryWriter writer, DocxPastedBlock[] blocks, Dictionary<DocxRunFormat, int> looks)
    {
        writer.Write(blocks.Length);
        foreach (DocxPastedBlock block in blocks)
        {
            writer.Write(block.Table is not null);
            if (block.Table is { } table) WritePastedTable(writer, table, looks);
            else WritePastedParagraph(writer, block.Paragraph!, withLists: true, looks);
        }
    }

    private static DocxPastedBlock[] ReadPastedBlocks(BinaryReader reader, int depth, List<DocxRunFormat> looks)
    {
        var blocks = new DocxPastedBlock[ReadPastedCount(reader)];
        for (int i = 0; i < blocks.Length; i++)
            blocks[i] = reader.ReadBoolean() ? new DocxPastedBlock(null, ReadPastedTable(reader, depth, looks)) : new DocxPastedBlock(ReadPastedParagraph(reader, withLists: true, looks));
        return blocks;
    }

    private static DocxPastedTable ReadPastedTable(BinaryReader reader, int depth, List<DocxRunFormat> looks)
    {
        if (depth > DocxPastedTable.MaxDepth) throw new InvalidDataException("Tables in one another past the most.");
        string? properties = ReadOptionalString(reader);
        var widths = new int[ReadPastedCount(reader)];
        for (int i = 0; i < widths.Length; i++) widths[i] = reader.ReadInt32();
        var styles = new string[ReadPastedCount(reader)];
        for (int i = 0; i < styles.Length; i++) styles[i] = reader.ReadString();
        var rows = new DocxPastedRow[ReadPastedCount(reader)];
        for (int i = 0; i < rows.Length; i++)
        {
            int before = reader.ReadInt32();
            string? rowProperties = ReadOptionalString(reader);
            var cells = new DocxPastedCell[ReadPastedCount(reader)];
            for (int j = 0; j < cells.Length; j++)
            {
                int span = reader.ReadInt32();
                bool isCovered = reader.ReadBoolean();
                string? cellProperties = ReadOptionalString(reader);
                cells[j] = new DocxPastedCell(ReadPastedBlocks(reader, depth + 1, looks), span, isCovered) { Properties = cellProperties };
            }
            rows[i] = new DocxPastedRow(cells, before) { Properties = rowProperties };
        }
        return new DocxPastedTable(rows) { Properties = properties, Widths = widths.Length == 0 ? null : widths, Styles = styles.Length == 0 ? null : styles };
    }

    private static DocxParagraphReplaceRange ReadReplaceRange(BinaryReader reader)
    {
        int offset = reader.ReadInt32(), endBlock = reader.ReadInt32(), endOffset = reader.ReadInt32(), count = reader.ReadInt32();
        if (count < 1 || count > MaxRecordLength) throw new InvalidDataException($"Bad line count {count}.");
        var lines = new string[count];
        for (int i = 0; i < count; i++) lines[i] = reader.ReadString();
        return new DocxParagraphReplaceRange(offset, endBlock, endOffset, lines);
    }

    private const byte EditInsert = 1, EditDelete = 2, EditSplit = 3, EditSetProperties = 4;

    private readonly string _journalPath;
    private readonly string _documentPath;
    private long _documentLength;
    private long _documentLastWriteTicksUtc;
    private uint _salt;
    private uint _nextSequence;
    private FileStream? _file;          // opened on the first append (or on open, when a journal is there)

    public DocxEditJournalState State { get; private set; }

    /// <summary>
    /// The records found on open (replayed when <see cref="State"/> is Recoverable), read from the file one record at a
    /// time as they are enumerated: the journal is never read whole. Only whole changes are found: a change in parts
    /// whose parts were not all written (a crash, a failed write) is a torn tail, cut off on open.
    /// </summary>
    public IEnumerable<DocxEditJournalRecord> FoundRecords
    {
        get
        {
            if (_foundCount == 0) yield break;
            using var file = new FileStream(_journalPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 16);
            file.Position = _foundStart;
            for (int i = 0; i < _foundCount; i++)
            {
                if (!TryReadRecord(file, _foundSalt, (uint)i, out DocxEditJournalRecord? record)) yield break;
                yield return record!;
            }
        }
    }

    /// <summary>How many records <see cref="FoundRecords"/> holds.</summary>
    public int FoundRecordCount => _foundCount;

    private int _foundCount;
    private long _foundStart;
    private uint _foundSalt;

    /// <summary>Test hook: the largest single read the journal made from its file (records are read one at a time).</summary>
    internal static long LargestReadForTest;

    /// <summary>Test hook: the next write fails (an <see cref="IOException"/>) after this many more bytes; -1 = never.</summary>
    internal static long FailWriteAfterBytesForTest = -1;
    /// <summary>Test hook: called where that write stopped (a program killed there).</summary>
    internal static Action? HalfWrittenForTest;

    /// <summary>
    /// A flush failed, or a write did and the file could not be cut back to its last whole record: every later append is refused until it is opened again
    /// (<see cref="OpenAgainIfLost"/>), so no edit is held that the journal does not have.
    /// </summary>
    private volatile bool _isLost;
    internal bool IsLost => _isLost;
    /// <summary>Where the last whole record ends in the file.</summary>
    private long _wholeLength;

    public string JournalPath => _journalPath;

    // Journals attached in this process: a second document on the same file would write the same journal.
    private static readonly HashSet<string> OpenJournals = new(StringComparer.OrdinalIgnoreCase);

    private DocxEditJournal(string journalPath, string documentPath, long documentLength, long documentLastWriteTicksUtc)
    {
        _journalPath = journalPath;
        _documentPath = documentPath;
        _documentLength = documentLength;
        _documentLastWriteTicksUtc = documentLastWriteTicksUtc;
        _salt = NewSalt();
    }

    /// <summary>The journal file for <paramref name="documentPath"/> inside <paramref name="journalFolder"/>.</summary>
    public static string PathFor(string journalFolder, string documentPath)
    {
        string key = Path.GetFullPath(documentPath).ToUpperInvariant();   // Windows paths compare case-insensitively
        using var sha = SHA256.Create();
        byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(key));
        var name = new StringBuilder(hash.Length * 2);
        foreach (byte b in hash) name.Append(b.ToString("x2"));
        return Path.Combine(journalFolder, name + FileExtension);
    }

    /// <summary>
    /// Opens the journal of the document whose current stamp is (<paramref name="documentLength"/>,
    /// <paramref name="documentLastWriteTicksUtc"/>): reads what is there and sets <see cref="State"/>.
    /// A Recoverable journal is cut after its last good record and appended to from there.
    /// </summary>
    public static DocxEditJournal Open(string journalFolder, string documentPath, long documentLength, long documentLastWriteTicksUtc)
    {
        string fullPath = Path.GetFullPath(documentPath);
        var journal = new DocxEditJournal(PathFor(journalFolder, fullPath), fullPath, documentLength, documentLastWriteTicksUtc);
        lock (OpenJournals)
            if (!OpenJournals.Add(journal._journalPath))
                throw new InvalidOperationException("This document's journal is already attached to another open copy of it.");
        try { journal.ReadExisting(); }
        catch { journal.Dispose(); throw; }
        return journal;
    }

    public void Append(DocxEditJournalRecord record) => AppendChange([record]);

    /// <summary>
    /// Appends the records of one change, all or nothing: when a write fails, the file is cut back to where the change
    /// began (and the error goes to the caller), so the journal never holds part of a change followed by later records.
    /// Should the cut fail too, the journal refuses every later append; on open, a change in parts missing parts is cut
    /// off as a torn tail (each record also carries its length and a CRC, so a torn record ends the replay).
    /// </summary>
    public void AppendChange(IEnumerable<DocxEditJournalRecord> records)
    {
        if (State == DocxEditJournalState.ChangedOutside)
            throw new InvalidOperationException("The journal holds edits of another version of the document: discard it first.");
        OpenAgainIfLost();
        if (_isLost)
            throw new IOException("The journal cannot be written (its disk is away, or records of it were lost): edits are refused until it can be, or the document is saved.");
        EnsureOpenForAppend();
        long start = _file!.Position;
        uint sequence = _nextSequence;
        try
        {
            foreach (DocxEditJournalRecord record in records)
            {
                WriteRecord(_file, sequence, Encode(record));
                sequence++;
            }
            _file.Flush(flushToDisk: false);
            _nextSequence = sequence;
            _wholeLength = _file.Position;
            Interlocked.Increment(ref _changesWritten);
        }
        catch
        {
            try
            {
                _file.Flush(flushToDisk: false);
                _file.SetLength(start);
                _file.Position = start;
            }
            catch { _isLost = true; }
            Interlocked.Increment(ref _changesWritten);
            throw;
        }
    }

    /// <summary>
    /// Forces the appended records to the disk (power-loss safe). Costs a disk flush: call it on idle, not per keystroke, and not under the
    /// document's lock - appends go on beside it (VS Code writes its backups on a queue of their own, never in the model's edit path:
    /// workingCopyBackupService.ts ioOperationQueues). Returns once every record written before the call is on the disk;
    /// one appended meanwhile stays for the next flush (<see cref="HasRecordsToFlush"/>). One flush at a time: the second waits, and does nothing
    /// when the first took its records too. Closing the file (close, save, discard) waits for it, so the handle lives as long as the flush.
    /// </summary>
    /// <exception cref="IOException">The disk refused it: the records stay to be flushed, the next call tries again.</exception>
    /// <exception cref="ObjectDisposedException">The journal was closed before its last records were flushed.</exception>
    public void FlushToDisk()
    {
        lock (_diskFlushGate)
        {
            // read before the flush: the changes counted are with the OS already (AppendChange), later ones are not claimed
            long written = Interlocked.Read(ref _changesWritten);
            if (written == Interlocked.Read(ref _changesOnDisk)) return;
            if (_isDisposed) throw new ObjectDisposedException(nameof(DocxEditJournal));
            try
            {
                BeforeDiskFlushForTest?.Invoke();
#if NETFRAMEWORK
                _file?.Flush(flushToDisk: true);
#else
                // on the handle, not the stream, which is the appending thread's
                if (_handle is not null) RandomAccess.FlushToDisk(_handle);
#endif
                if (_isLost) throw new IOException("The journal's file is not open: its disk was away.");
            }
            catch { _isLost = true; throw; }      // a handle of a disk that went away works no more, also when the disk is back
            Interlocked.Exchange(ref _changesOnDisk, written);
        }
    }

    /// <summary>
    /// After a write or a flush failed: the file is opened again, and goes on when all its records are in it still (read through: the disk may have lost some). Asked under the
    /// document's lock, before an append, a flush or a save; costs one read of the journal, after a failure alone. Not there yet, or records gone: it stays lost.
    /// </summary>
    internal void OpenAgainIfLost()
    {
        if (!_isLost) return;
        lock (_diskFlushGate)
        {
            if (_isDisposed) return;
            CloseHandle();
            BeforeOpenAgainForTest?.Invoke();
            if (_nextSequence == 0) { _isLost = false; return; }      // no record: made anew with the next one
            try
            {
                FileStream file = OpenJournalFile(FileMode.Open);
                try
                {
                    bool isWhole = TryReadHeader(file, out _, out uint salt, out _, out _, out _) && salt == _salt;
                    for (uint i = 0; isWhole && i < _nextSequence; i++) isWhole = SkipRecord(file, _salt, i);
                    if (isWhole && file.Position == _wholeLength)
                    {
                        file.SetLength(_wholeLength);
                        Interlocked.Increment(ref _changesWritten);
                        (_file, _isLost) = (file, false);
                    }
                }
                finally { if (_isLost) { file.Dispose(); ForgetHandle(); } }
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }      // away still
        }
    }

    /// <summary>Whether the file changed since what the last successful <see cref="FlushToDisk"/> covers.</summary>
    internal bool HasRecordsToFlush => Interlocked.Read(ref _changesWritten) != Interlocked.Read(ref _changesOnDisk);

    // counted after each change of the file (records appended, a failed or torn tail cut off), never set back
    private long _changesWritten, _changesOnDisk;
    private bool _isDisposed;

    /// <summary>Counts up when the records are let go of (saved, given up): an original kept for the ones before is not of the ones after.</summary>
    internal int Generation { get; private set; }

    /// <summary>The document was closed.</summary>
    internal bool IsClosed => _isDisposed;

    /// <summary>Test hook: runs inside a disk flush, before the disk is asked (holds it open, or fails it).</summary>
    internal Action? BeforeDiskFlushForTest;

    /// <summary>Test hook: runs before a lost file is opened again, nothing holding it.</summary>
    internal Action? BeforeOpenAgainForTest;

    private readonly object _diskFlushGate = new();
#if NETFRAMEWORK
    /// <summary>Whether appends may run beside <see cref="FlushToDisk"/>; false: it is called under the document's lock.</summary>
    public const bool FlushesBesideAppends = false;
    private const FileOptions Options = FileOptions.None;
#else
    /// <summary>Whether appends may run beside <see cref="FlushToDisk"/>; false: it is called under the document's lock.</summary>
    public const bool FlushesBesideAppends = true;
    private Microsoft.Win32.SafeHandles.SafeFileHandle? _handle;
    // overlapped: Windows does the operations on any other handle one after the other, so an append waited for the whole disk flush
    // (measured in run 51126849668: 5.5 s, against 0.02 ms beside it)
    private const FileOptions Options = FileOptions.Asynchronous;
#endif

    private FileStream OpenJournalFile(FileMode mode)
    {
        var file = new FileStream(_journalPath, mode, FileAccess.ReadWrite, FileShare.Read, 4096, Options);
#if !NETFRAMEWORK
        _handle = file.SafeFileHandle;
#endif
        return file;
    }

    /// <summary>After a save: the saved file is the new base (its stamp), the records are gone; a new salt invalidates any left behind.</summary>
    public void Reset(long documentLength, long documentLastWriteTicksUtc)
    {
        Generation++;
        _documentLength = documentLength;
        _documentLastWriteTicksUtc = documentLastWriteTicksUtc;
        _salt = NewSalt();
        _nextSequence = 0;
        State = DocxEditJournalState.Empty;
        _foundCount = 0;
        CloseFile();
        _isLost = false;
        Interlocked.Exchange(ref _changesOnDisk, Interlocked.Read(ref _changesWritten));     // no records left to flush
        if (File.Exists(_journalPath)) File.Delete(_journalPath);   // the next edit writes a new header
        DeleteOriginals(_journalPath);
        ForgetNewVersion();
    }

    private string NewVersionPath => _journalPath + ".saving";

    /// <summary>
    /// The new version a save is about to swap in (its length and write time): should the save be cut short, the next opening knows by it that the new version
    /// found beside the document holds this journal's edits, not another program's. Not written: that version is kept for the user, no more.
    /// </summary>
    public void NoteNewVersion((long Length, long LastWriteTicksUtc) made)
    {
        try { File.WriteAllText(NewVersionPath, made.Length + " " + made.LastWriteTicksUtc); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
    }

    /// <summary>The one noted by <see cref="NoteNewVersion"/> of a save that did not end; null: none.</summary>
    public (long Length, long LastWriteTicksUtc)? NotedNewVersion()
    {
        try
        {
            string[] noted = File.Exists(NewVersionPath) ? File.ReadAllText(NewVersionPath).Split(' ') : [];
            return noted.Length == 2 && long.TryParse(noted[0], out long length) && long.TryParse(noted[1], out long ticks) ? (length, ticks) : null;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { return null; }
    }

    public void ForgetNewVersion()
    {
        try { if (File.Exists(NewVersionPath)) File.Delete(NewVersionPath); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }      // it fits no other file
    }

    /// <summary>The found file went on after its last whole change (a power cut, or a program ended while writing): edits may be missing.</summary>
    public bool IsCutShort { get; private set; }

    /// <summary>
    /// Drops the journal and its records (the user chose not to recover them). Those of other versions stay beside, unless
    /// <paramref name="withOtherVersions"/>: the document itself is deleted.
    /// </summary>
    public void Discard(bool withOtherVersions = false)
    {
        Clear();
        if (!withOtherVersions) return;
        KeptOtherVersions = false;
        foreach (string file in Directory.Exists(Path.GetDirectoryName(_journalPath)) ? Directory.GetFiles(Path.GetDirectoryName(_journalPath)!, Path.GetFileNameWithoutExtension(_journalPath) + "-v*") : [])
            try { File.Delete(file); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }      // held: left, of a document that is gone
    }

    /// <summary>An empty journal for the same file.</summary>
    private void Clear() => Reset(_documentLength, _documentLastWriteTicksUtc);

    /// <summary>Edits of another version were found by this opening and put beside (also when edits of this version were taken up in their place).</summary>
    public bool KeptOtherVersions { get; private set; }

    /// <summary>Closes the file; an empty journal (no edits since the last save) is deleted.</summary>
    public void Dispose()
    {
        bool empty = _file is not null && _nextSequence == 0;
        CloseFile(isLast: true);
        lock (OpenJournals) OpenJournals.Remove(_journalPath);
        if (empty && File.Exists(_journalPath)) File.Delete(_journalPath);
    }

    private void CloseFile(bool isLast = false)
    {
        lock (_diskFlushGate)
        {
            _isDisposed |= isLast;
            CloseHandle();
        }
    }

    private void CloseHandle()
    {
        try { _file?.Dispose(); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }      // what a disk that went away did not take; the records are read again before the file goes on
        _file = null;
        ForgetHandle();
    }

    private void ForgetHandle()
    {
#if !NETFRAMEWORK
        _handle = null;
#endif
    }

    private void EnsureOpenForAppend()
    {
        if (_file is not null) return;
        Directory.CreateDirectory(Path.GetDirectoryName(_journalPath)!);
        _file = OpenJournalFile(FileMode.Create);
        byte[] header = Header();
        _file.Write(header, 0, header.Length);
    }

    // ── file format ─────────────────────────────────────────────────────────────
    // header: magic[8] version:u16 salt:u32 length:i64 ticks:i64 pathLength:i32 path:utf8 crc:u32 (over all before it)
    // record: length:i32 (payload) sequence:u32 salt:u32 payload crc:u32 (over sequence, salt, payload)

    private byte[] Header()
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true))
        {
            writer.Write(Magic);
            writer.Write(FormatVersion);
            writer.Write(_salt);
            writer.Write(_documentLength);
            writer.Write(_documentLastWriteTicksUtc);
            byte[] path = Encoding.UTF8.GetBytes(_documentPath);
            writer.Write(path.Length);
            writer.Write(path);
        }
        byte[] body = buffer.ToArray();
        DocxPackageCrc32 crc = DocxPackageCrc32.Start();
        crc.Append(body, 0, body.Length);
        buffer.Write(BitConverter.GetBytes(crc.Value), 0, 4);
        return buffer.ToArray();
    }

    private int HeaderLength() => Magic.Length + 2 + 4 + 8 + 8 + 4 + Encoding.UTF8.GetByteCount(_documentPath) + 4;

    private void WriteRecord(Stream file, uint sequence, byte[] payload)
    {
        var record = new byte[4 + 4 + 4 + payload.Length + 4];
        BitConverter.GetBytes(payload.Length).CopyTo(record, 0);
        BitConverter.GetBytes(sequence).CopyTo(record, 4);
        BitConverter.GetBytes(_salt).CopyTo(record, 8);
        payload.CopyTo(record, 12);
        DocxPackageCrc32 crc = DocxPackageCrc32.Start();
        crc.Append(record, 4, 8 + payload.Length);
        BitConverter.GetBytes(crc.Value).CopyTo(record, 12 + payload.Length);
        if (FailWriteAfterBytesForTest >= 0)
        {
            long allowed = FailWriteAfterBytesForTest;
            if (allowed < record.Length)
            {
                FailWriteAfterBytesForTest = -1;
                file.Write(record, 0, (int)allowed);
                file.Flush();
                HalfWrittenForTest?.Invoke();
                throw new IOException("Test: the journal write failed halfway.");
            }
            FailWriteAfterBytesForTest -= record.Length;
        }
        file.Write(record, 0, record.Length);
    }

    /// <summary>
    /// Where the journal ends, by its salt and its count of records; "": it holds none. A host that keeps the one it was told with each edit's answer knows after a crash which edits
    /// it had no answer for (<see cref="KeepUpTo"/>).
    /// </summary>
    public string Place => _nextSequence == 0 ? "" : $"{_salt:x8}-{_nextSequence}";

    /// <summary>
    /// The records found after <paramref name="place"/> go: edits of a host that had no answer for them and makes them again (VS Code sends again what was not acknowledged, ipc.net.ts
    /// PersistentProtocol <c>endAcceptReconnection</c>). A place of another journal, or past its end: every record stays.
    /// </summary>
    public void KeepUpTo(string place)
    {
        if (State != DocxEditJournalState.Recoverable || KeptOtherVersions) return;
        if (place == "") { KeepFound(0); return; }
        string[] parts = place.Split('-');
        if (parts.Length == 2 && parts[0] == _salt.ToString("x8") && int.TryParse(parts[1], out int count) && count > 0) KeepFound(count);
    }

    /// <summary>Cuts the found records after the first <paramref name="count"/> (a replay that stopped there): read again one at a time.</summary>
    public void KeepFound(int count)
    {
        if (count >= _foundCount || _file is null) return;
        long end = _foundStart;
        using (var file = new FileStream(_journalPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 16))
        {
            file.Position = _foundStart;
            for (int i = 0; i < count; i++)
                if (!SkipRecord(file, _foundSalt, (uint)i)) break;
            end = file.Position;
        }
        if (count == 0) { Clear(); return; }
        _file.SetLength(end);
        _file.Position = end;
        Interlocked.Increment(ref _changesWritten);
        _nextSequence = (uint)count;
        _wholeLength = end;
        _foundCount = count;
    }

    /// <summary>Where the journal of another version waits; a name of its own, so its kept originals are not taken for this journal's.</summary>
    private string KeptPathFor(ushort version) =>
        Path.Combine(Path.GetDirectoryName(_journalPath)!, Path.GetFileNameWithoutExtension(_journalPath) + "-v" + version + FileExtension);

    /// <summary>
    /// Puts the journal beside, as the one of its version. One there already was not taken up by its version, so it is of the document as it was
    /// before: it is replaced, unless it is the one of the two that fits the document now.
    /// </summary>
    private void KeepBeside(ushort version, bool isOfThisDocument)
    {
        string kept = KeptPathFor(version);
        bool stays = !isOfThisDocument && Fits(kept);
        string dropped = stays ? _journalPath : kept;
        if (File.Exists(dropped)) { WhenNotHeld(() => File.Delete(dropped)); DeleteOriginals(dropped); }
        if (!stays) MoveWithOriginals(_journalPath, kept);
    }

    private bool Fits(string journalPath)
    {
        if (!File.Exists(journalPath)) return false;
        using var file = new FileStream(journalPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 12);
        return TryReadHeader(file, out _, out _, out long length, out long ticks, out _) && length == _documentLength && ticks == _documentLastWriteTicksUtc;
    }

    /// <summary>The journal last: a program ending in between finds it where it was. An original there already is the same one, or is replaced.</summary>
    private static void MoveWithOriginals(string from, string to)
    {
        foreach ((string original, long ticks) in FindOriginals(from))
        {
            string target = OriginalPathFor(to, ticks);
            // one held all the while stays behind: the journal alone is enough while the document is unchanged
            try
            {
                WhenNotHeld(() =>
                {
                    if (File.Exists(target)) File.Delete(target);      // the time is in the name, so it is of the same version of the document
                    File.Move(original, target);
                });
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
        }
        WhenNotHeld(() => File.Move(from, to));
    }

    /// <summary>For tests: throws as a file held by another program does.</summary>
    internal static Action? BeforeKeepForTest;

    /// <summary>A virus scanner or a backup holds a file for a moment: tried again for a second, then its error is the caller's.</summary>
    private static void WhenNotHeld(Action action)
    {
        for (int attempt = 0; ; attempt++)
            try { BeforeKeepForTest?.Invoke(); action(); return; }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException && attempt < 20) { Thread.Sleep(50); }
    }

    /// <summary>A journal of this version that another version put beside, while the document is still the one it was made on.</summary>
    private bool TakeUpOwnVersion()
    {
        string kept = KeptPathFor(FormatVersion);
        if (!Fits(kept)) return false;
        MoveWithOriginals(kept, _journalPath);
        return true;
    }

    private void ReadExisting()
    {
        if (!File.Exists(_journalPath) && !TakeUpOwnVersion()) return;
        uint salt; long length, ticks; long end; int count = 0; bool isCutShort;
        using (var file = new FileStream(_journalPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 16))
        {
            bool ours = TryReadHeader(file, out ushort version, out salt, out length, out ticks, out string path)
                        && string.Equals(path, _documentPath, StringComparison.OrdinalIgnoreCase);
            _foundStart = file.Position;
            end = _foundStart;
            if (ours && version != FormatVersion)
            {
                // another version's, not decoded: anything after the header may be edits (its records may be framed otherwise too)
                bool holdsEdits = file.Length > _foundStart;
                file.Dispose();
                if (!holdsEdits) { File.Delete(_journalPath); return; }
                KeepBeside(version, length == _documentLength && ticks == _documentLastWriteTicksUtc);
                KeptOtherVersions = true;
                _foundStart = 0;
                if (TakeUpOwnVersion()) ReadExisting();
                if (State == DocxEditJournalState.Empty) State = DocxEditJournalState.OtherVersionKept;
                return;
            }
            if (ours)
            {
                // record by record; a change in parts counts only once its last part is read (all or nothing)
                int partsDue = 0, changesDue = 0, read = 0;
                while (TryReadRecord(file, salt, (uint)read, out DocxEditJournalRecord? record))
                {
                    read++;
                    if (partsDue > 0)
                    {
                        if (record is not DocxEditJournalBodyChangePart) break;          // a part was due: the change is torn
                        if (--partsDue > 0) continue;
                    }
                    else if (record is DocxEditJournalBodyChangePart) break;
                    else if (record is DocxEditJournalStep step)
                    {
                        if (changesDue > 0) break;
                        changesDue = step.Changes;
                        continue;
                    }
                    else if (changesDue > 0 && record is not (DocxEditJournalBodyChange or DocxEditJournalPartsChange)) break;      // the step is torn
                    else if (record is DocxEditJournalBodyChange { Parts: > 0 } head) { partsDue = head.Parts; continue; }
                    if (changesDue > 0 && --changesDue > 0) continue;       // a step counts only once its last change is read
                    count = read;
                    end = file.Position;
                }
                isCutShort = end < file.Length;
            }
            else { file.Dispose(); File.Delete(_journalPath); return; }   // not a journal of this document (or its header is torn)
        }
        IsCutShort = isCutShort;
        _foundCount = count;
        _foundSalt = salt;
        if (count == 0) { File.Delete(_journalPath); return; }

        if (length != _documentLength || ticks != _documentLastWriteTicksUtc)
        {
            State = DocxEditJournalState.ChangedOutside;
            return;
        }
        State = DocxEditJournalState.Recoverable;
        _salt = salt;
        _nextSequence = (uint)count;
        _file = OpenJournalFile(FileMode.Open);
        _file.SetLength(end);                    // a torn or stale tail (a record, or a change missing parts) is cut off
        _file.Position = _wholeLength = end;
        Interlocked.Increment(ref _changesWritten);      // the session that wrote the records found may not have flushed them
    }

    /// <summary>The journal's header is of another <see cref="FormatVersion"/>: its edits are not made again (only the header is read).</summary>
    internal static bool IsOfAnotherVersion(string journalPath)
    {
        using var file = new FileStream(journalPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return TryReadHeader(file, out ushort version, out _, out _, out _, out _) && version != FormatVersion;
    }

    private static bool ReadExactly(Stream file, byte[] buffer, int count)
    {
        if (count > LargestReadForTest) LargestReadForTest = count;
        int filled = 0;
        while (filled < count)
        {
            int n = file.Read(buffer, filled, count - filled);
            if (n <= 0) return false;
            filled += n;
        }
        return true;
    }

    private static bool TryReadHeader(Stream file, out ushort version, out uint salt, out long length, out long ticks, out string path)
    {
        version = 0; salt = 0; length = 0; ticks = 0; path = "";
        int fixedLength = Magic.Length + 2 + 4 + 8 + 8 + 4;
        var head = new byte[fixedLength];
        if (!ReadExactly(file, head, fixedLength)) return false;
        for (int i = 0; i < Magic.Length; i++) if (head[i] != Magic[i]) return false;
        version = BitConverter.ToUInt16(head, 8);
        int pathLength = BitConverter.ToInt32(head, 30);
        if (pathLength < 0 || pathLength > 1 << 16) return false;
        var rest = new byte[pathLength + 4];
        if (!ReadExactly(file, rest, rest.Length)) return false;
        DocxPackageCrc32 crc = DocxPackageCrc32.Start();
        crc.Append(head, 0, fixedLength);
        crc.Append(rest, 0, pathLength);
        if (crc.Value != BitConverter.ToUInt32(rest, pathLength)) return false;
        salt = BitConverter.ToUInt32(head, 10);
        length = BitConverter.ToInt64(head, 14);
        ticks = BitConverter.ToInt64(head, 22);
        path = Encoding.UTF8.GetString(rest, 0, pathLength);
        return true;
    }

    /// <summary>Reads the next record (length, sequence, salt, payload, CRC) and decodes it; false (position unknown) when it is torn or not this journal's.</summary>
    private static bool TryReadRecord(Stream file, uint salt, uint sequence, out DocxEditJournalRecord? record)
    {
        record = null;
        if (!TryReadRecordBytes(file, salt, sequence, out byte[]? bytes, out int length)) return false;
        try { record = Decode(bytes!, 8, length); }
        catch (Exception e) when (e is EndOfStreamException or InvalidDataException or ArgumentException or FormatException or IOException) { return false; }   // a record this version cannot read ends the replay
        return true;
    }

    private static bool SkipRecord(Stream file, uint salt, uint sequence) => TryReadRecordBytes(file, salt, sequence, out _, out _);

    // bytes = sequence, salt, payload, crc (the length read first); the payload starts at 8
    private static bool TryReadRecordBytes(Stream file, uint salt, uint sequence, out byte[]? bytes, out int length)
    {
        bytes = null;
        var lengthBytes = new byte[4];
        length = 0;
        if (!ReadExactly(file, lengthBytes, 4)) return false;
        length = BitConverter.ToInt32(lengthBytes, 0);
        if (length <= 0 || length > MaxRecordLength || file.Length - file.Position < 8L + length + 4) return false;
        bytes = new byte[8 + length + 4];
        if (!ReadExactly(file, bytes, bytes.Length)) return false;
        if (BitConverter.ToUInt32(bytes, 0) != sequence || BitConverter.ToUInt32(bytes, 4) != salt) return false;
        DocxPackageCrc32 crc = DocxPackageCrc32.Start();
        crc.Append(bytes, 0, 8 + length);
        return crc.Value == BitConverter.ToUInt32(bytes, 8 + length);
    }

    private static byte[] Encode(DocxEditJournalRecord record)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true))
        {
            switch (record)
            {
                case DocxEditJournalUndo: writer.Write(KindUndo); break;
                case DocxEditJournalRedo: writer.Write(KindRedo); break;
                case DocxEditJournalOverlaysTaken: writer.Write(KindOverlaysTaken); break;
                case DocxEditJournalStep step: writer.Write(KindStep); writer.Write(step.Changes); writer.Write((byte)step.Kind); break;
                case DocxEditJournalSettingOutsideUndo setting:
                    writer.Write(KindSettingOutsideUndo); writer.Write(setting.Name); WriteOptionalString(writer, setting.Xml);
                    break;
                case DocxEditJournalPartsChange parts:
                    writer.Write(KindPartsChange); writer.Write(parts.CaretBlock); writer.Write(parts.Changes.Length);
                    foreach (DocxLiveBody.PartChange change in parts.Changes)
                    {
                        WritePartKey(writer, change.Key);
                        writer.Write(change.Start); WriteOptionalString(writer, change.Removed); WriteOptionalString(writer, change.Inserted);
                        WriteRegistration(writer, change.Registration);
                    }
                    break;
                case DocxEditJournalPartsHeld held:
                    writer.Write(KindPartsHeld); writer.Write(held.Parts.Count);
                    foreach ((DocxPartKey key, DocxLiveBody.HeldPart part) in held.Parts)
                    {
                        WritePartKey(writer, key);
                        WriteOptionalString(writer, part.Now); WriteOptionalString(writer, part.InFile); WriteRegistration(writer, part.Registration);
                        WriteOptionalString(writer, part.After); writer.Write(part.IsFirst); writer.Write(part.IsSetOutside); WriteOptionalString(writer, part.TextForElements);
                    }
                    break;
                case DocxEditJournalBodyChangePart part:
                    writer.Write(KindBodyChangePart);
                    writer.Write(part.Bytes.Length); writer.Write(part.Bytes);
                    break;
                case DocxEditJournalBodyChange change:
                    if (change.Styles is { } styles)       // before the change itself, written as without them
                    {
                        writer.Write(KindBodyChangeWithStyles); writer.Write(styles.Length);
                        foreach (DocxEditJournalStyle style in styles)
                        {
                            writer.Write(style.Id); writer.Write(style.Xml is not null);
                            if (style.Xml is not null) writer.Write(style.Xml);
                        }
                    }
                    writer.Write(change.Parts > 0 ? KindBodyChangeInParts : change.Note is null ? KindBodyChange : KindBodyAndNoteChange);
                    writer.Write(change.Start); writer.Write(change.RemovedLength); writer.Write(change.CaretBlock);
                    if (change.Parts > 0) { writer.Write(change.Parts); writer.Write(change.Note is not null); }
                    writer.Write(change.Inserted.Length); writer.Write(change.Inserted);
                    if (change.Note is { } note) WriteNote(writer, note);
                    break;
                case DocxEditJournalNotesHeld held:
                    writer.Write(KindNotesHeld); writer.Write(held.Notes.Length);
                    foreach (DocxEditJournalNote one in held.Notes) WriteNote(writer, one);
                    break;
                case DocxEditJournalEdit { BlockIndex: int block, Edit: DocxRunEdit edit }:
                    writer.Write(KindEdit);
                    writer.Write(block);
                    writer.Write(edit.RunIndex);
                    switch (edit)
                    {
                        case DocxRunInsertText insert: writer.Write(EditInsert); writer.Write(insert.Offset); writer.Write(insert.Text); break;
                        case DocxRunDeleteText delete: writer.Write(EditDelete); writer.Write(delete.Offset); writer.Write(delete.Length); break;
                        case DocxRunSplit split: writer.Write(EditSplit); writer.Write(split.Offset); break;
                        case DocxRunSetProperties properties:
                            writer.Write(EditSetProperties);
                            writer.Write(properties.PropertiesXml is not null);
                            if (properties.PropertiesXml is not null) writer.Write(properties.PropertiesXml);
                            break;
                        default: throw new ArgumentException($"Unknown edit {edit.GetType().Name}.", nameof(record));
                    }
                    break;
                case DocxEditJournalParagraph { BlockIndex: int paragraphBlock, Edit: DocxParagraphEdit paragraphEdit }:
                    writer.Write(KindParagraph);
                    writer.Write(paragraphBlock);
                    if (paragraphEdit.OfSelection) writer.Write(ParagraphOfSelection);
                    if (paragraphEdit.PointIsStart) writer.Write(ParagraphPointIsStart);
                    if (paragraphEdit.TypedBefore > 0) { writer.Write(ParagraphTypedOn); writer.Write(paragraphEdit.TypedBefore); }
                    byte sides = SidesOf(paragraphEdit);
                    if (sides != 0)
                    {
                        writer.Write(ParagraphAtPlaces); writer.Write(sides);      // the edit itself follows
                        if (paragraphEdit.PlacesBefore is { } placesBefore) writer.Write(placesBefore);
                        if (paragraphEdit.EndPlacesBefore is { } endPlacesBefore) writer.Write(endPlacesBefore);
                    }
                    switch (paragraphEdit)
                    {
                        case DocxParagraphSplit split: writer.Write(ParagraphSplit); writer.Write(split.RunIndex); writer.Write(split.Offset); break;
                        case DocxParagraphEnter enter: writer.Write(ParagraphEnter); writer.Write(enter.Offset); WriteRunFormat(writer, enter.Format); break;
                        case DocxParagraphJoinNext: writer.Write(ParagraphJoinNext); break;
                        case DocxParagraphReplaceRangeFormatted formatted:
                            bool withLists = formatted.Paragraphs.Any(paragraph => paragraph.ListKind is not null);
                            writer.Write(withLists ? ParagraphReplaceRangeFormattedWithLists : ParagraphReplaceRangeFormatted); writer.Write(formatted.Offset); writer.Write(formatted.EndBlock); writer.Write(formatted.EndOffset);
                            writer.Write(formatted.Paragraphs.Length);
                            var looks = new Dictionary<DocxRunFormat, int>();
                            foreach (DocxPastedParagraph paragraph in formatted.Paragraphs) WritePastedParagraph(writer, paragraph, withLists, looks);
                            break;
                        case DocxPasteTable pasteTable:
                            writer.Write(ParagraphPasteTable); writer.Write(pasteTable.Offset); writer.Write(pasteTable.EndBlock); writer.Write(pasteTable.EndOffset);
                            WritePastedTable(writer, pasteTable.Table, []);
                            break;
                        case DocxPasteBlocks pasteBlocks:
                            writer.Write(ParagraphPasteBlocks); writer.Write(pasteBlocks.Offset); writer.Write(pasteBlocks.EndBlock); writer.Write(pasteBlocks.EndOffset);
                            WritePastedBlocks(writer, pasteBlocks.Blocks, []);
                            break;
                        case DocxParagraphReplaceRange range:
                            writer.Write(ParagraphReplaceRange);
                            writer.Write(range.Offset); writer.Write(range.EndBlock); writer.Write(range.EndOffset);
                            writer.Write(range.Lines.Length);
                            foreach (string line in range.Lines) writer.Write(line);
                            break;
                        case DocxParagraphFormatRange format:
                            writer.Write(format.ToDocumentEnd ? ParagraphFormatRangeToDocumentEnd : format.ResetParagraphs ? ParagraphFormatRangeResetting : ParagraphFormatRange); writer.Write(format.Offset); writer.Write(format.EndBlock); writer.Write(format.EndOffset);
                            if (format.ToDocumentEnd) writer.Write(format.ResetParagraphs);
                            WriteRunFormat(writer, format.Format);
                            break;
                        case DocxInsertTable insertTable:
                            writer.Write(ParagraphInsertTable); writer.Write(insertTable.Offset); writer.Write(insertTable.Rows); writer.Write(insertTable.Columns);
                            break;
                        case DocxTableEdit tableEdit:
                            writer.Write(ParagraphTableEdit); writer.Write(tableEdit.Offset); writer.Write(tableEdit.EndOffset); writer.Write((byte)tableEdit.Command);
                            break;
                        case DocxSplitCell splitCell:
                            writer.Write(ParagraphSplitCell); writer.Write(splitCell.Offset); writer.Write(splitCell.EndOffset); writer.Write(splitCell.Rows); writer.Write(splitCell.Columns);
                            break;
                        case DocxParagraphSetStyle style:
                            // the places matter in a table only; a range without them (an API caller's) keeps the older record
                            bool styleInRange = style.Offset != 0 || style.EndOffset != int.MaxValue;
                            writer.Write(styleInRange ? ParagraphSetStyleInRange : ParagraphSetStyle);
                            if (styleInRange) { writer.Write(style.Offset); writer.Write(style.EndOffset); }
                            writer.Write(style.EndBlock);
                            writer.Write(style.StyleName is not null);
                            if (style.StyleName is not null) writer.Write(style.StyleName);
                            writer.Write(style.StyleDefinition is not null);
                            if (style.StyleDefinition is not null) writer.Write(style.StyleDefinition);
                            break;
                        case DocxParagraphCreateStyle create:
                            writer.Write(create.StyleId is null ? ParagraphCreateStyle : ParagraphCreateStyleWithId);
                            if (create.StyleId is not null) writer.Write(create.StyleId);
                            writer.Write(create.EndBlock); writer.Write(create.StyleName); writer.Write(create.Offset); writer.Write(create.EndOffset);
                            writer.Write(create.Format is not null);
                            if (create.Format is not null) WriteRunFormat(writer, create.Format);
                            break;
                        case DocxParagraphUpdateStyle update:
                            writer.Write(ParagraphUpdateStyle); writer.Write(update.EndBlock); writer.Write(update.StyleName); writer.Write(update.Offset); writer.Write(update.EndOffset);
                            writer.Write(update.StyleDefinition ?? "");
                            writer.Write(update.Format is not null);
                            if (update.Format is not null) WriteRunFormat(writer, update.Format);
                            break;
                        case DocxRenameStyle rename: writer.Write(RenameStyle); writer.Write(rename.StyleId); writer.Write(rename.NewName); break;
                        case DocxDeleteStyle deleted: writer.Write(DeleteStyle); writer.Write(deleted.StyleId); break;
                        case DocxParagraphSetFormat paragraphFormat:
                            bool formatInRange = paragraphFormat.Offset != 0 || paragraphFormat.EndOffset != int.MaxValue;
                            writer.Write(formatInRange ? ParagraphSetFormatInRange : ParagraphSetFormat);
                            if (formatInRange) { writer.Write(paragraphFormat.Offset); writer.Write(paragraphFormat.EndOffset); }
                            writer.Write(paragraphFormat.EndBlock); writer.Write(paragraphFormat.Format.Encode());
                            break;
                        case DocxParagraphSort sortParagraphs:
                            writer.Write(ParagraphSort); writer.Write(sortParagraphs.EndBlock); writer.Write(sortParagraphs.Descending);
                            break;
                        case DocxParagraphReplaceSpans spans:
                            writer.Write(ParagraphReplaceSpans); writer.Write(spans.EndBlock); writer.Write(spans.Replacement);
                            writer.Write(spans.Places.Length);
                            foreach (DocxReplacedPlaces places in spans.Places)
                            {
                                writer.Write(places.Block); writer.Write(places.StartsAndLengths.Length);
                                foreach (int place in places.StartsAndLengths) writer.Write(place);
                            }
                            break;
                        case DocxParagraphReplaceEach each: writer.Write(ParagraphReplaceEach); WriteReplaceEach(writer, each); break;
                        case DocxParagraphRemoveField removeField: writer.Write(ParagraphRemoveField); writer.Write(removeField.Offset); writer.Write(removeField.Backward); break;
                        case DocxParagraphInsertNote insertNote:
                            writer.Write(insertNote.Kind == WordDocumentNoteKind.Endnote ? ParagraphInsertEndnote : ParagraphInsertNote); writer.Write(insertNote.Offset); writer.Write(insertNote.NoteId);
                            break;
                        case DocxSetNoteProperties noteProperties:
                            writer.Write(ParagraphSetNoteProperties); writer.Write((byte)noteProperties.Kind); writer.Write(noteProperties.Position);
                            writer.Write(noteProperties.Format); writer.Write(noteProperties.Start); writer.Write((byte)noteProperties.Restart);
                            break;
                        case DocxParagraphSetNoteText noteText:
                            writer.Write(ParagraphSetNoteText); writer.Write(noteText.Ordinal);
                            writer.Write(noteText.Lines.Length);
                            foreach (string line in noteText.Lines) writer.Write(line);
                            break;
                        case DocxParagraphEditNote editNote:
                            writer.Write(ParagraphEditNote); writer.Write(editNote.Ordinal);
                            WriteStorySteps(writer, editNote.Steps);
                            break;
                        case DocxEditHeaderFooter headerFooter:
                            writer.Write(ParagraphEditHeaderFooter); writer.Write(headerFooter.PartName); writer.Write(headerFooter.ContinuesUndoStep);
                            WriteStorySteps(writer, headerFooter.Steps);
                            break;
                        case DocxSwitchHeaderFooter headerSwitch:
                            writer.Write(ParagraphSwitchHeaderFooter); writer.Write((byte)headerSwitch.What); writer.Write(headerSwitch.IsOn); writer.Write(headerSwitch.IsWholeDocument);
                            break;
                        case DocxLinkHeaderFooter link:
                            writer.Write(ParagraphSwitchHeaderFooter); writer.Write((byte)(LinkedKinds + (link.IsFooter ? 3 : 0) + (int)link.Kind)); writer.Write(link.IsLinked); writer.Write(false);
                            break;
                        case DocxInsertField field:
                            writer.Write(ParagraphInsertField); writer.Write(field.Offset); writer.Write(field.Code); writer.Write(field.Result is not null);
                            if (field.Result is not null) writer.Write(field.Result);
                            writer.Write(field.EndBlock); writer.Write(field.EndOffset);
                            break;
                        case DocxParagraphDeleteNote deleteNote: writer.Write(ParagraphDeleteNote); writer.Write(deleteNote.Ordinal); break;
                        case DocxParagraphReplaceText { Format: not null } formattedText:
                            writer.Write(ParagraphReplaceTextFormatted); writer.Write(formattedText.Offset); writer.Write(formattedText.Length); writer.Write(formattedText.Text);
                            writer.Write(formattedText.ContinuesUndoStep); writer.Write(formattedText.ClearFormat); WriteRunFormat(writer, formattedText.Format);
                            break;
                        case DocxParagraphReplaceText replace: writer.Write(replace.ClearFormat ? ParagraphReplaceTextClearingFormat : replace.ContinuesUndoStep ? ParagraphReplaceTextContinuingStep : ParagraphReplaceText); writer.Write(replace.Offset); writer.Write(replace.Length); writer.Write(replace.Text); break;
                        default: throw new ArgumentException($"Unknown paragraph edit {paragraphEdit.GetType().Name}.", nameof(record));
                    }
                    break;
                default: throw new ArgumentException($"Unknown record {record.GetType().Name}.", nameof(record));
            }
        }
        return buffer.ToArray();
    }

    private static DocxParagraphReplaceSpans ReadReplaceSpans(BinaryReader reader)
    {
        int endBlock = reader.ReadInt32();
        string replacement = reader.ReadString();
        var places = new DocxReplacedPlaces[reader.ReadInt32()];
        for (int i = 0; i < places.Length; i++)
        {
            int block = reader.ReadInt32();
            var startsAndLengths = new int[reader.ReadInt32()];
            for (int j = 0; j < startsAndLengths.Length; j++) startsAndLengths[j] = reader.ReadInt32();
            places[i] = new DocxReplacedPlaces(block, startsAndLengths);
        }
        return new DocxParagraphReplaceSpans(endBlock, places, replacement);
    }

    private static DocxParagraphCreateStyle ReadCreateStyle(BinaryReader reader, string? styleId) =>
        new(reader.ReadInt32(), reader.ReadString(), reader.ReadInt32(), reader.ReadInt32(), reader.ReadBoolean() ? ReadRunFormat(reader) : null, styleId);

    private static void WriteNote(BinaryWriter writer, DocxEditJournalNote note)
    {
        writer.Write((byte)note.Kind); writer.Write(note.Id);
        writer.Write(note.Xml is not null);
        if (note.Xml is not null) writer.Write(note.Xml);
    }

    private static DocxEditJournalNote ReadNote(BinaryReader reader)
    {
        byte kind = reader.ReadByte();
        if (kind > 1) throw new InvalidDataException("Bad note kind in a record.");
        return new DocxEditJournalNote((WordDocumentNoteKind)kind, reader.ReadInt32(), reader.ReadBoolean() ? reader.ReadString() : null);
    }

    private static DocxEditJournalRecord Decode(byte[] bytes, int offset, int length)
    {
        using var reader = new BinaryReader(new MemoryStream(bytes, offset, length, writable: false), Encoding.UTF8);
        byte kind = reader.ReadByte();
        switch (kind)
        {
            case KindUndo: return new DocxEditJournalUndo();
            case KindRedo: return new DocxEditJournalRedo();
            case KindOverlaysTaken: return new DocxEditJournalOverlaysTaken();
            case KindStep:
                return reader.ReadInt32() is > 0 and var changes && reader.ReadByte() is <= (byte)DocxEditJournalStepKind.Redone and var stepKind ? new DocxEditJournalStep(changes, (DocxEditJournalStepKind)stepKind) : throw new InvalidDataException("Bad step.");
            case KindSettingOutsideUndo: return new DocxEditJournalSettingOutsideUndo(reader.ReadString(), ReadOptionalString(reader));
            case KindPartsChange:
            {
                int partsCaret = reader.ReadInt32(), count = reader.ReadInt32();
                if (count < 1 || count > length) throw new InvalidDataException("Bad parts change.");
                var set = new DocxLiveBody.PartChange[count];
                for (int i = 0; i < count; i++)
                {
                    set[i] = new DocxLiveBody.PartChange(ReadPartKey(reader), reader.ReadInt32(), ReadOptionalString(reader), ReadOptionalString(reader), ReadRegistration(reader));
                }
                return new DocxEditJournalPartsChange(set, partsCaret);
            }
            case KindPartsHeld:
            {
                int heldCount = reader.ReadInt32();
                if (heldCount < 1 || heldCount > length) throw new InvalidDataException("Bad held parts.");
                var heldParts = new List<(DocxPartKey, DocxLiveBody.HeldPart)>();
                for (int i = 0; i < heldCount; i++)
                    heldParts.Add((ReadPartKey(reader), new DocxLiveBody.HeldPart(ReadOptionalString(reader), ReadOptionalString(reader), ReadRegistration(reader),
                                                                                    ReadOptionalString(reader), reader.ReadBoolean(), reader.ReadBoolean(), ReadOptionalString(reader))));
                return new DocxEditJournalPartsHeld(heldParts);
            }
            case KindBodyChangePart:
            {
                int partLength = reader.ReadInt32();
                if (partLength < 0 || partLength > MaxRecordLength) throw new InvalidDataException("Bad body change part.");
                return new DocxEditJournalBodyChangePart(reader.ReadBytes(partLength));
            }
            case KindBodyChangeWithStyles:
            {
                int count = reader.ReadInt32();
                if (count < 0 || count > length) throw new InvalidDataException("Bad style count.");
                var styles = new DocxEditJournalStyle[count];
                for (int i = 0; i < count; i++) styles[i] = new DocxEditJournalStyle(reader.ReadString(), reader.ReadBoolean() ? reader.ReadString() : null);
                int at = (int)reader.BaseStream.Position;
                return Decode(bytes, offset + at, length - at) is DocxEditJournalBodyChange change ? change with { Styles = styles }
                    : throw new InvalidDataException("A style change without its body change.");
            }
            case KindBodyChange:
            case KindBodyAndNoteChange:
            case KindBodyChangeInParts:
            {
                int start = reader.ReadInt32(), removed = reader.ReadInt32(), caret = reader.ReadInt32();
                int parts = 0;
                bool hasNote = kind == KindBodyAndNoteChange;
                if (kind == KindBodyChangeInParts)
                {
                    parts = reader.ReadInt32();
                    hasNote = reader.ReadBoolean();
                    if (parts <= 0) throw new InvalidDataException("Bad body change part count.");
                }
                int insertedLength = reader.ReadInt32();
                if (start < 0 || removed < 0 || insertedLength < 0 || insertedLength > MaxRecordLength) throw new InvalidDataException("Bad body change record.");
                byte[] inserted = reader.ReadBytes(insertedLength);
                DocxEditJournalNote? note = null;
                if (hasNote) note = ReadNote(reader);
                return new DocxEditJournalBodyChange(start, removed, inserted, caret, note, parts);
            }
            case KindNotesHeld:
            {
                int count = reader.ReadInt32();
                if (count < 0 || count > length) throw new InvalidDataException("Bad note count.");
                var notes = new DocxEditJournalNote[count];
                for (int i = 0; i < count; i++) notes[i] = ReadNote(reader);
                return new DocxEditJournalNotesHeld(notes);
            }
            case KindEdit:
                int block = reader.ReadInt32();
                int run = reader.ReadInt32();
                byte type = reader.ReadByte();
                DocxRunEdit edit = type switch
                {
                    EditInsert => new DocxRunInsertText(run, reader.ReadInt32(), reader.ReadString()),
                    EditDelete => new DocxRunDeleteText(run, reader.ReadInt32(), reader.ReadInt32()),
                    EditSplit => new DocxRunSplit(run, reader.ReadInt32()),
                    EditSetProperties => new DocxRunSetProperties(run, reader.ReadBoolean() ? reader.ReadString() : null),
                    _ => throw new InvalidDataException($"Unknown edit type {type}."),
                };
                return new DocxEditJournalEdit(block, edit);
            case KindParagraph:
                int paragraphBlock = reader.ReadInt32();
                byte paragraphType = reader.ReadByte();
                bool isOfSelection = paragraphType == ParagraphOfSelection;
                if (isOfSelection) paragraphType = reader.ReadByte();
                bool pointIsStart = paragraphType == ParagraphPointIsStart;
                if (pointIsStart) paragraphType = reader.ReadByte();
                int typedBefore = 0;
                if (paragraphType == ParagraphTypedOn) (typedBefore, paragraphType) = (reader.ReadInt32(), reader.ReadByte());
                int? placesBeforeRead = null, endPlacesRead = null;
                byte sides = 0;
                if (paragraphType == ParagraphAtPlaces)
                {
                    sides = reader.ReadByte();
                    if ((sides & 16) != 0) placesBeforeRead = reader.ReadInt32();
                    if ((sides & 32) != 0) endPlacesRead = reader.ReadInt32();
                    paragraphType = reader.ReadByte();
                }
                DocxParagraphEdit paragraphEdit = paragraphType switch
                {
                    ParagraphEnter => new DocxParagraphEnter(reader.ReadInt32(), ReadRunFormat(reader)),
                    ParagraphSplit => new DocxParagraphSplit(reader.ReadInt32(), reader.ReadInt32()),
                    ParagraphJoinNext => new DocxParagraphJoinNext(),
                    ParagraphReplaceText => new DocxParagraphReplaceText(reader.ReadInt32(), reader.ReadInt32(), reader.ReadString()),
                    ParagraphReplaceRange => ReadReplaceRange(reader),
                    ParagraphFormatRange => new DocxParagraphFormatRange(reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32(), ReadRunFormat(reader)),
                    ParagraphSetStyle => new DocxParagraphSetStyle(reader.ReadInt32(), reader.ReadBoolean() ? reader.ReadString() : null, reader.ReadBoolean() ? reader.ReadString() : null),
                    ParagraphReplaceTextContinuingStep => new DocxParagraphReplaceText(reader.ReadInt32(), reader.ReadInt32(), reader.ReadString(), ContinuesUndoStep: true),
                    ParagraphReplaceSpans => ReadReplaceSpans(reader),
                    ParagraphReplaceEach => ReadReplaceEach(reader),
                    ParagraphRemoveField => new DocxParagraphRemoveField(reader.ReadInt32(), reader.ReadBoolean()),
                    ParagraphInsertNote => new DocxParagraphInsertNote(reader.ReadInt32(), NoteId: reader.ReadInt32()),
                    ParagraphInsertEndnote => new DocxParagraphInsertNote(reader.ReadInt32(), WordDocumentNoteKind.Endnote, reader.ReadInt32()),
                    ParagraphSetNoteProperties => ReadSetNoteProperties(reader),
                    ParagraphSetFormat => new DocxParagraphSetFormat(reader.ReadInt32(), DocxParagraphFormat.Decode(reader.ReadString())),
                    ParagraphInsertTable => new DocxInsertTable(reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32()),
                    ParagraphTableEdit => new DocxTableEdit(reader.ReadInt32(), reader.ReadInt32(), (DocxTableCommand)reader.ReadByte()),
                    ParagraphSplitCell => new DocxSplitCell(reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32()),
                    ParagraphSetStyleInRange => ReadSetStyleInRange(reader),
                    ParagraphCreateStyle => ReadCreateStyle(reader, null),
                    ParagraphCreateStyleWithId => ReadCreateStyle(reader, reader.ReadString()),
                    ParagraphUpdateStyle => new DocxParagraphUpdateStyle(reader.ReadInt32(), reader.ReadString(), reader.ReadInt32(), reader.ReadInt32(),
                        reader.ReadString() is { Length: > 0 } definition ? definition : null, reader.ReadBoolean() ? ReadRunFormat(reader) : null),
                    RenameStyle => new DocxRenameStyle(reader.ReadString(), reader.ReadString()),
                    DeleteStyle => new DocxDeleteStyle(reader.ReadString()),
                    ParagraphSetFormatInRange => ReadSetFormatInRange(reader),
                    ParagraphSort => new DocxParagraphSort(reader.ReadInt32(), reader.ReadBoolean()),
                    ParagraphSetNoteText => ReadSetNoteText(reader),
                    ParagraphEditNote => new DocxParagraphEditNote(reader.ReadInt32(), ReadStorySteps(reader)),
                    ParagraphEditHeaderFooter => ReadEditHeaderFooter(reader),
                    ParagraphSwitchHeaderFooter => ReadSwitchHeaderFooter(reader),
                    ParagraphInsertField => new DocxInsertField(reader.ReadInt32(), reader.ReadString(), reader.ReadBoolean() ? reader.ReadString() : null, reader.ReadInt32(), reader.ReadInt32()),
                    ParagraphDeleteNote => new DocxParagraphDeleteNote(reader.ReadInt32()),
                    ParagraphFormatRangeToDocumentEnd => ReadFormatToDocumentEnd(reader),
                    ParagraphFormatRangeResetting => new DocxParagraphFormatRange(reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32(), ReadRunFormat(reader), ResetParagraphs: true),
                    ParagraphReplaceTextClearingFormat => new DocxParagraphReplaceText(reader.ReadInt32(), reader.ReadInt32(), reader.ReadString(), ClearFormat: true),
                    ParagraphReplaceRangeFormatted => ReadReplaceRangeFormatted(reader, withLists: false),
                    ParagraphReplaceRangeFormattedWithLists => ReadReplaceRangeFormatted(reader, withLists: true),
                    ParagraphPasteTable => new DocxPasteTable(reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32(), ReadPastedTable(reader, 0, [])),
                    ParagraphPasteBlocks => new DocxPasteBlocks(reader.ReadInt32(), reader.ReadInt32(), reader.ReadInt32(), ReadPastedBlocks(reader, 0, [])),
                    ParagraphReplaceTextFormatted => new DocxParagraphReplaceText(reader.ReadInt32(), reader.ReadInt32(), reader.ReadString(),
                        ContinuesUndoStep: reader.ReadBoolean(), ClearFormat: reader.ReadBoolean(), Format: ReadRunFormat(reader)),
                    _ => throw new InvalidDataException($"Unknown paragraph edit type {paragraphType}."),
                };
                if ((sides & 15) != 0 && paragraphEdit is DocxParagraphFormatRange ranged)
                    paragraphEdit = ranged with { StartsPastNested = (sides & 1) == 0 ? null : (sides & 2) != 0, EndsPastNested = (sides & 4) == 0 ? null : (sides & 8) != 0 };
                if (typedBefore != 0) paragraphEdit = paragraphEdit with { TypedBefore = typedBefore };
                if ((sides & 48) != 0) paragraphEdit = paragraphEdit with { PlacesBefore = placesBeforeRead, EndPlacesBefore = endPlacesRead };
                if (pointIsStart) paragraphEdit = paragraphEdit with { PointIsStart = true };
                return new DocxEditJournalParagraph(paragraphBlock, isOfSelection ? paragraphEdit with { OfSelection = true } : paragraphEdit);
            default: throw new InvalidDataException($"Unknown record kind {kind}.");
        }
    }

    private static DocxParagraphSetStyle ReadSetStyleInRange(BinaryReader reader)
    {
        int offset = reader.ReadInt32(), endOffset = reader.ReadInt32(), endBlock = reader.ReadInt32();
        return new DocxParagraphSetStyle(endBlock, reader.ReadBoolean() ? reader.ReadString() : null, reader.ReadBoolean() ? reader.ReadString() : null, offset, endOffset);
    }

    private static DocxParagraphSetFormat ReadSetFormatInRange(BinaryReader reader)
    {
        int offset = reader.ReadInt32(), endOffset = reader.ReadInt32(), endBlock = reader.ReadInt32();
        return new DocxParagraphSetFormat(endBlock, DocxParagraphFormat.Decode(reader.ReadString()), offset, endOffset);
    }

    private static DocxSetNoteProperties ReadSetNoteProperties(BinaryReader reader)
    {
        byte kind = reader.ReadByte();
        string position = reader.ReadString(), format = reader.ReadString();
        int start = reader.ReadInt32();
        byte restart = reader.ReadByte();
        if (kind > 1 || restart > 2) throw new InvalidDataException("Bad note properties record.");
        return new DocxSetNoteProperties((WordDocumentNoteKind)kind, position, format, start, (WordDocumentNoteRestart)restart);
    }

    /// <summary>In a header and footer command's record: from here on the six kinds a link to the section before is for.</summary>
    private const byte LinkedKinds = 16;

    private static DocxParagraphEdit ReadSwitchHeaderFooter(BinaryReader reader)
    {
        byte what = reader.ReadByte();
        if (what is >= LinkedKinds and < LinkedKinds + 6)
        {
            var link = new DocxLinkHeaderFooter((DocxHeaderFooterKind)((what - LinkedKinds) % 3), what - LinkedKinds >= 3, reader.ReadBoolean());
            reader.ReadBoolean();
            return link;
        }
        if (what > (byte)DocxHeaderFooterSwitch.DifferentOddAndEven) throw new InvalidDataException($"Unknown header and footer command {what}.");
        return new DocxSwitchHeaderFooter((DocxHeaderFooterSwitch)what, reader.ReadBoolean(), reader.ReadBoolean());
    }

    private static DocxEditHeaderFooter ReadEditHeaderFooter(BinaryReader reader)
    {
        string partName = reader.ReadString();
        bool continues = reader.ReadBoolean();
        return new DocxEditHeaderFooter(partName, ReadStorySteps(reader), continues);
    }

    private static void WriteStorySteps(BinaryWriter writer, DocxNoteStep[] steps)
    {
        writer.Write(steps.Length);
        foreach (DocxNoteStep step in steps)
        {
            byte[] inner = Encode(new DocxEditJournalParagraph(step.Paragraph, step.Edit));
            writer.Write(inner.Length); writer.Write(inner);
        }
    }

    /// <summary>The steps of an edit of a note, a header or a footer.</summary>
    private static DocxNoteStep[] ReadStorySteps(BinaryReader reader)
    {
        int count = reader.ReadInt32();
        if (count < 0 || count > MaxRecordLength) throw new InvalidDataException("Bad note edit record.");
        var steps = new List<DocxNoteStep>();
        for (int i = 0; i < count; i++)
        {
            int length = reader.ReadInt32();
            if (length < 0 || length > MaxRecordLength) throw new InvalidDataException("Bad note edit record.");
            byte[] inner = reader.ReadBytes(length);
            if (inner.Length != length || Decode(inner, 0, length) is not DocxEditJournalParagraph { Edit: DocxParagraphEdit edit, BlockIndex: int paragraph } || edit is DocxParagraphEditNote or DocxEditHeaderFooter)
                throw new InvalidDataException("Bad note edit record.");
            steps.Add(new DocxNoteStep(paragraph, edit));
        }
        return steps.ToArray();
    }

    private static DocxParagraphSetNoteText ReadSetNoteText(BinaryReader reader)
    {
        int ordinal = reader.ReadInt32(), count = reader.ReadInt32();
        if (count < 0 || count > MaxRecordLength) throw new InvalidDataException("Bad note text record.");
        var lines = new string[count];
        for (int i = 0; i < count; i++) lines[i] = reader.ReadString();
        return new DocxParagraphSetNoteText(ordinal, lines);
    }

    private static uint NewSalt()
    {
        var bytes = new byte[4];
        using (var random = RandomNumberGenerator.Create()) random.GetBytes(bytes);
        return BitConverter.ToUInt32(bytes, 0);
    }
}
