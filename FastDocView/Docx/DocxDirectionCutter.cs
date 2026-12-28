using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// <see cref="DocxTextDirection"/>'s cut made in a paragraph's bytes, or in a pasted line's XML, without its tags read into runs: the bytes of a run before its text and those of the same run turned are worked out
/// once for each look there is and written again round every part, so a replacement in every paragraph costs its bytes. What it writes is what <see cref="DocxTextDirection.Directed"/> makes.
/// LibreOffice does none of it in a Replace All (ndtxt.cxx SwTextNode::ReplaceText changes the text and moves the attributes): a paragraph's directions are worked out where it is laid out
/// (porlay.cxx SwScriptInfo::InitScriptInfo) and once more where it is written (writerwordglue.cxx GetPseudoCharRuns). Our text is the file's own bytes, which a save copies, so it is cut where they are made.
/// One for each worker of a Replace All, for one edit.
/// </summary>
internal sealed class DocxDirectionCutter(Func<string, DocxParagraphDirection> directionOf)
{
    /// <summary>A run of one text: its bytes up to the w:t (its tag, its properties), and those of the run turned.</summary>
    private sealed record Look(byte[] Open, byte[] Turned);

    private readonly List<(byte[] Open, bool OfStyle, Look? Look)> _looks = [];
    private readonly DocxByteWriter _uncut = new();
    private readonly DocxParagraphText.Pieces _pieces = new();
    private byte[]? _properties;      // the last paragraph's w:pPr, and its direction
    private DocxParagraphDirection _direction;

    private static ReadOnlySpan<byte> Close => "</w:t></w:r>"u8;
    private const string CloseText = "</w:t></w:r>", Preserved = " xml:space=\"preserve\">";
    private const int Looks = 16;      // (a paragraph has a few; the oldest goes)

    /// <summary>The pieces of the paragraph a change was made in, and by how many bytes each grew: told while it is written, for <see cref="TryCut"/>.</summary>
    public List<(int Piece, int BytesGrown)> Touched { get; } = [];
    /// <summary>The new text that may need runs of its own, by its places in the new text: told in the same way.</summary>
    public List<(int From, int Length)> Places { get; } = [];
    /// <summary>The letters beside the paragraph's changes, for <see cref="DocxTextDirection.IsOfRun"/>.</summary>
    public DocxTextDirection.Nearest Letters { get; } = new(countsDigits: false);

    /// <summary>The next paragraph begins.</summary>
    public void Clear()
    {
        Touched.Clear();
        Places.Clear();
        Letters.Begin();
    }

    // the paragraph being cut
    private readonly DocxTextDirection.Cutting _cutting = new();
    private Func<int, bool>? _isPieceRightToLeft;
    private DocxTextDirection.RunCut? _cutPiece;
    private DocxByteWriter _made = null!;
    private int[] _ends = [];
    private int _copied;
    private bool _isDone;
    private DocxParagraphDirection _paragraph;

    /// <summary>
    /// The paragraph just written to <paramref name="made"/> with <paramref name="changes"/> of <paramref name="old"/>, its text (in <paramref name="pieces"/>): the text at <see cref="Places"/> of the new one,
    /// put in whole, in runs of its directions. False: a place is in a run that holds more than one text, left to the full editor.
    /// </summary>
    public bool TryCut(DocxByteWriter made, ReadOnlySpan<char> old, DocxParagraphText.Pieces pieces, ReadOnlySpan<DocxTextChange> changes)
    {
        _uncut.Clear();
        _uncut.Write(made.Written());
        int length = TextAfter(old, changes);
        // where the pieces are now
        _pieces.Clear();
        if (_ends.Length < pieces.Count) _ends = new int[Math.Max(pieces.Count, 2 * _ends.Length)];
        for (int i = 0, next = 0, touched = 0, bytes = 0, moved = 0, run = -1, runStart = 0; i < pieces.Count; i++)
        {
            DocxParagraphText.Piece piece = pieces[i];
            int end = piece.CharStart + piece.CharCount, start = piece.CharStart + moved, grown = 0;
            for (; next < changes.Length && changes[next].Offset < end; next++) moved += changes[next].Text.Length - (changes[next].EndOffset - changes[next].Offset);
            if (touched < Touched.Count && Touched[touched].Piece == i) grown = Touched[touched++].BytesGrown;
            if (piece.RunStart != run) (run, runStart) = (piece.RunStart, piece.RunStart + bytes);
            _ends[i] = end + moved;
            _pieces.Add(new(piece.TagStart < 0 ? -1 : piece.TagStart + bytes, piece.TextStart + bytes, piece.TextLength + grown, start, _ends[i] - start, runStart, piece.IsRightToLeft));
            bytes += grown;
        }
        (_made, _copied, _isDone, _paragraph) = (made, 0, true, DirectionOf(_uncut.Written()));
        made.Clear();
        _cutting.Each(_text.AsMemory(0, length), _ends, pieces.Count, Places, _paragraph.IsRightToLeft, isWhole: true, isLast: true, typedBefore: 0,
                      _isPieceRightToLeft ??= piece => _pieces[piece].IsRightToLeft ?? _paragraph.AreRunsRightToLeft, _cutPiece ??= CutPiece);
        if (_isDone) made.Write(_uncut.Written().Slice(_copied));
        return _isDone;
    }

    private void CutPiece(int run, bool isRightToLeft, List<int> cuts, bool isFirstOther)
    {
        DocxParagraphText.Piece piece = _pieces[run];
        ReadOnlySpan<byte> xml = _uncut.Written();
        int start = piece.RunStart, textEnd = piece.TextStart + piece.TextLength;
        if (!_isDone || piece.TagStart < 0 || LookOf(xml.Slice(start, piece.TagStart - start), _paragraph.AreRunsRightToLeft) is not { } look || !xml.Slice(textEnd).StartsWith(Close)) { _isDone = false; return; }
        ReadOnlySpan<byte> tag = xml.Slice(piece.TagStart, piece.TextStart - piece.TagStart);
        bool isPreserved = tag.IndexOf("xml:space"u8) >= 0;
        _made.Write(xml.Slice(_copied, start - _copied));
        for (int i = 0, from = 0; i <= cuts.Count; i++)
        {
            int to = i < cuts.Count ? cuts[i] : piece.CharCount, first = piece.CharStart + from;
            _made.Write(isFirstOther ^ (i & 1) != 0 ? look.Turned : look.Open);
            if (isPreserved || !char.IsWhiteSpace(_text[first]) && !char.IsWhiteSpace(_text[piece.CharStart + to - 1])) _made.Write(tag);
            else
            {
                _made.Write(tag.Slice(0, tag.Length - 1));
                _made.Write(" xml:space=\"preserve\">"u8);
            }
            _made.WriteEscaped(_text, first, to - from);
            _made.Write(Close);
            from = to;
        }
        _copied = textEnd + Close.Length;
    }

    private char[] _text = new char[256];

    /// <summary>The text with the changes made, in <see cref="_text"/>; its length.</summary>
    private int TextAfter(ReadOnlySpan<char> old, ReadOnlySpan<DocxTextChange> changes)
    {
        int length = old.Length;
        foreach (DocxTextChange change in changes) length += change.Text.Length - (change.EndOffset - change.Offset);
        if (_text.Length < length) _text = new char[Math.Max(length, 2 * _text.Length)];
        int copied = 0, at = 0;
        foreach (DocxTextChange change in changes)
        {
            old.Slice(copied, change.Offset - copied).CopyTo(_text.AsSpan(at));
            at += change.Offset - copied;
            change.Text.AsSpan().CopyTo(_text.AsSpan(at));
            at += change.Text.Length;
            copied = change.EndOffset;
        }
        old.Slice(copied).CopyTo(_text.AsSpan(at));
        return length;
    }

    /// <summary>The paragraph's direction, asked once for paragraphs of the same properties one after another.</summary>
    public DocxParagraphDirection DirectionOf(ReadOnlySpan<byte> paragraph)
    {
        ReadOnlySpan<byte> rest = paragraph.Slice(DocxParagraphText.TagEnd(paragraph, 0) + 1), properties = default;
        if (rest.StartsWith("<w:pPr>"u8))
        {
            int end = rest.IndexOf("</w:pPr>"u8);
            properties = end < 0 ? paragraph : rest.Slice(0, end + "</w:pPr>"u8.Length);
            if (properties.IndexOf("<w:pPrChange"u8) >= 0) properties = paragraph;
        }
        else if (rest.IndexOf("pPr"u8) >= 0) properties = paragraph;
        if (_properties is null || !properties.SequenceEqual(_properties))
        {
            _properties = properties.ToArray();
            _direction = directionOf(properties.Length == paragraph.Length ? Encoding.UTF8.GetString(_properties) : $"<w:p>{Encoding.UTF8.GetString(_properties)}</w:p>");
        }
        return _direction;
    }

    /// <summary>The look of a run that begins with <paramref name="open"/> and goes on with its one text; null: it holds something else before it.</summary>
    private Look? LookOf(ReadOnlySpan<byte> open, bool ofStyle)
    {
        foreach ((byte[] known, bool knownOfStyle, Look? look) in _looks) if (ofStyle == knownOfStyle && open.SequenceEqual(known)) return look;
        byte[] bytes = open.ToArray();
        Look? made = null;
        if (Turned(Encoding.UTF8.GetString(bytes), ofStyle) is { } turned) made = new Look(bytes, Encoding.UTF8.GetBytes(turned.Open));
        if (_looks.Count == Looks) _looks.RemoveAt(0);
        _looks.Add((bytes, ofStyle, made));
        return made;
    }

    /// <summary>What a run of one text begins with when it is turned, and whether it is right-to-left now; null: it is no run of one text.</summary>
    private static (string Open, bool IsRightToLeft)? Turned(string open, bool ofStyle)
    {
        const string Rest = "<w:t>x" + CloseText;
        if (!DocxRunEditor.IsOneText(open + Rest)) return null;
        bool isRightToLeft = DocxTextDirection.IsRightToLeft(open + Rest, ofStyle);
        string turned = DocxTextDirection.Turned(open + Rest, !isRightToLeft, ofStyle);
        return turned.EndsWith(Rest, StringComparison.Ordinal) ? (turned.Substring(0, turned.Length - Rest.Length), isRightToLeft) : null;
    }

    // ---- Pasted lines ----

    /// <summary>A paragraph of one line in one run: what stands before the run, the run up to its text, the same turned, its text's tag, and what follows the text.</summary>
    private sealed record Shape(string Before, string Open, string TurnedOpen, string Tag, string After, bool IsRunRightToLeft, bool IsParagraphRightToLeft);

    private readonly List<Shape> _shapes = [];
    private readonly StringBuilder _line = new();

    /// <summary>A paragraph whose whole text is <paramref name="line"/>, put in whole, in runs of its directions; null: it is not of one run.</summary>
    public string? CutLine(string paragraph, string line)
    {
        string text = DocxEditXmlText.Escape(line);
        Shape? shape = null;
        foreach (Shape known in _shapes) if (IsOf(paragraph, text, known)) { shape = known; break; }
        if (shape is null)
        {
            if ((shape = ShapeOf(paragraph, line)) is null) return null;
            if (_shapes.Count == Looks) _shapes.RemoveAt(0);
            _shapes.Add(shape);
        }
        if (DocxTextDirection.SidesOfLine(line, shape.IsRunRightToLeft, shape.IsParagraphRightToLeft) is not { } sides) return paragraph;
        StringBuilder made = _line.Clear().Append(shape.Before);
        bool isPlain = text.Length == line.Length;      // (no character of it escaped)
        bool isPreserved = shape.Tag.IndexOf("xml:space", StringComparison.Ordinal) >= 0;
        for (int from = 0; from < line.Length;)
        {
            int to = from + 1;
            while (to < line.Length && sides[to] == sides[from]) to++;
            made.Append(sides[from] == shape.IsRunRightToLeft ? shape.Open : shape.TurnedOpen);
            if (isPreserved || !char.IsWhiteSpace(line[from]) && !char.IsWhiteSpace(line[to - 1])) made.Append(shape.Tag);
            else made.Append(shape.Tag, 0, shape.Tag.Length - 1).Append(Preserved);
            if (isPlain) made.Append(line, from, to - from);
            else made.Append(DocxEditXmlText.Escape(line.Substring(from, to - from)));
            made.Append(CloseText);
            from = to;
        }
        return made.Append(shape.After, CloseText.Length, shape.After.Length - CloseText.Length).ToString();
    }

    private static bool IsOf(string paragraph, string text, Shape shape)
    {
        int open = shape.Before.Length, tag = open + shape.Open.Length, start = tag + shape.Tag.Length;
        return paragraph.Length == start + text.Length + shape.After.Length
            && string.CompareOrdinal(paragraph, start, text, 0, text.Length) == 0 && string.CompareOrdinal(paragraph, tag, shape.Tag, 0, shape.Tag.Length) == 0
            && string.CompareOrdinal(paragraph, open, shape.Open, 0, shape.Open.Length) == 0 && string.CompareOrdinal(paragraph, 0, shape.Before, 0, open) == 0
            && string.CompareOrdinal(paragraph, start + text.Length, shape.After, 0, shape.After.Length) == 0;
    }

    private Shape? ShapeOf(string paragraph, string line)
    {
        if (DocxNoteFields.MayHold(paragraph)) return null;
        (int start, int end, string text)[] runs = [.. DocxRunEditor.Runs(paragraph).Where(run => run.text.Length > 0)];
        if (runs.Length != 1 || runs[0].text != line) return null;
        string run = paragraph.Substring(runs[0].start, runs[0].end - runs[0].start), text = DocxEditXmlText.Escape(line);
        if (!run.EndsWith(">" + text + CloseText, StringComparison.Ordinal)) return null;
        int at = run.Length - text.Length - CloseText.Length, tag = run.LastIndexOf('<', at - 1);
        string opening = run.Substring(tag, at - tag);
        DocxParagraphDirection direction = directionOf(paragraph);
        if (!opening.StartsWith("<w:t>", StringComparison.Ordinal) && !opening.StartsWith("<w:t ", StringComparison.Ordinal) || Turned(run.Substring(0, tag), direction.AreRunsRightToLeft) is not { } turned) return null;
        return new Shape(paragraph.Substring(0, runs[0].start), run.Substring(0, tag), turned.Open, opening, paragraph.Substring(runs[0].start + at + text.Length), turned.IsRightToLeft, direction.IsRightToLeft);
    }
}
