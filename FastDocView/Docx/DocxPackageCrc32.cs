namespace FastDocView.Docx;

/// <summary>
/// The zip CRC-32 (APPNOTE 4.4.7: polynomial 0xEDB88320, reflected, initial and final value 0xFFFFFFFF),
/// fed in pieces. Table-driven, one table per process; pure managed (net48 has no System.IO.Hashing).
/// </summary>
internal struct DocxPackageCrc32
{
    private static readonly uint[] Table = BuildTable();
    private uint _state;

    public static DocxPackageCrc32 Start() => new() { _state = 0xFFFFFFFF };

    public void Append(byte[] buffer, int offset, int count)
    {
        uint state = _state;
        for (int i = offset, end = offset + count; i < end; i++)
            state = Table[(state ^ buffer[i]) & 0xFF] ^ (state >> 8);
        _state = state;
    }

    public readonly uint Value => _state ^ 0xFFFFFFFF;

    private static uint[] BuildTable()
    {
        var table = new uint[256];
        for (uint n = 0; n < 256; n++)
        {
            uint c = n;
            for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320 ^ (c >> 1) : c >> 1;
            table[n] = c;
        }
        return table;
    }
}
