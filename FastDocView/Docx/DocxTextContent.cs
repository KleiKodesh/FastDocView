namespace FastDocView.Docx;

/// <summary>
/// Whether a w:t or a w:delText holds something. White space at its ends is dropped unless xml:space="preserve" (Word: scripts/word-section-mark-probe.ps1,
/// runs 51682135614 and 51682902882; LibreOffice trims it too: OOXMLFastContextHandler::text, TrimXMLWhitespace), so one with nothing else in it
/// holds nothing. Only the element's own xml:space decides in Word, not its run's. Other spaces (no-break, em, ideographic) are kept. Fed as the text is read, a piece at a time.
/// </summary>
internal struct DocxTextContent
{
    private readonly bool _isPreserved;
    // a character reference being read ("&#32;"): its digits' value; -1 none open, -2 "&", -3 "&#", -4 "&#x"
    private int _reference = -1;
    private bool _isHexadecimal = false;

    /// <param name="tag">The element's start tag, or its attributes alone.</param>
    public DocxTextContent(ReadOnlySpan<byte> tag)
    {
        int at = tag.IndexOf("xml:space"u8);
        _isPreserved = at >= 0 && tag.Slice(at).IndexOf("preserve"u8) >= 0;
    }

    /// <summary>Takes the next piece of the text; true once a character that is kept is met.</summary>
    public bool HoldsMore(ReadOnlySpan<byte> text)
    {
        if (_isPreserved) return text.Length > 0;
        foreach (byte b in text)
        {
            if (_reference == -1)
            {
                if (b == (byte)'&') { _reference = -2; _isHexadecimal = false; }
                else if (!IsWhiteSpace(b)) return true;
            }
            else if (_reference == -2)
            {
                if (b != (byte)'#') return true;         // &amp; and the like
                _reference = -3;
            }
            else if (_reference == -3 && b == (byte)'x') { _reference = -4; _isHexadecimal = true; }
            else if (b == (byte)';')
            {
                if (!IsWhiteSpace(_reference)) return true;
                _reference = -1;
            }
            else
            {
                int digit = b - '0' is >= 0 and <= 9 and var number ? number : _isHexadecimal && (b | 0x20) - 'a' is >= 0 and <= 5 and var letter ? letter + 10 : -1;
                if (digit < 0) return true;
                _reference = Math.Max(_reference, 0) * (_isHexadecimal ? 16 : 10) + digit;
                if (_reference > ' ') return true;
            }
        }
        return false;
    }

    /// <summary>XML's white space (production S).</summary>
    private static bool IsWhiteSpace(int character) => character is ' ' or '\t' or '\n' or '\r';
}
