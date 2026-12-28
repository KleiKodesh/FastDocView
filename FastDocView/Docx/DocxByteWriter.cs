using System.Text;

namespace FastDocView.Docx;

/// <summary>Bytes written one after another into one growing array, used again for the next block.</summary>
internal sealed class DocxByteWriter
{
    private byte[] _bytes = new byte[4096];

    public int Length { get; private set; }

    public void Clear() => Length = 0;

    /// <summary>What was written from <paramref name="start"/> on.</summary>
    public ReadOnlySpan<byte> Written(int start = 0) => _bytes.AsSpan(start, Length - start);

    public void Write(ReadOnlySpan<byte> bytes)
    {
        Reserve(bytes.Length);
        bytes.CopyTo(_bytes.AsSpan(Length));
        Length += bytes.Length;
    }

    /// <summary>Puts bytes in at a place written before; what follows it moves.</summary>
    public void Insert(int at, ReadOnlySpan<byte> bytes)
    {
        Reserve(bytes.Length);
        _bytes.AsSpan(at, Length - at).CopyTo(_bytes.AsSpan(at + bytes.Length));
        bytes.CopyTo(_bytes.AsSpan(at));
        Length += bytes.Length;
    }

    /// <summary>Text as a w:t holds it (<see cref="DocxEditXmlText.Escape"/>), in UTF-8.</summary>
    public void WriteEscaped(string text)
    {
        if (text.IndexOfAny(Escaped) >= 0) text = DocxEditXmlText.Escape(text);
        Reserve(Encoding.UTF8.GetMaxByteCount(text.Length));
        Length += Encoding.UTF8.GetBytes(text, 0, text.Length, _bytes, Length);
    }

    /// <summary>The same of a part of a text.</summary>
    public void WriteEscaped(char[] text, int start, int count)
    {
        if (text.AsSpan(start, count).IndexOfAny('&', '<', '>') >= 0) { WriteEscaped(new string(text, start, count)); return; }
        Reserve(Encoding.UTF8.GetMaxByteCount(count));
        Length += Encoding.UTF8.GetBytes(text, start, count, _bytes, Length);
    }

    private static readonly char[] Escaped = ['&', '<', '>'];

    private void Reserve(int count)
    {
        if (Length + count > _bytes.Length) Array.Resize(ref _bytes, Math.Max(Length + count, _bytes.Length * 2));
    }
}
