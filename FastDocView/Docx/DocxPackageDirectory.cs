using System.Security.Cryptography;

namespace FastDocView.Docx;

/// <summary>
/// Whether a .docx written again is the one it was, without reading its text: a zip's central directory names every part with its CRC-32 and its lengths. The tail of the
/// file is read, a few KB. The same parts packed another way are not told to be the same (the lengths and places are then others), which costs a reopening and no more.
/// </summary>
internal static class DocxPackageDirectory
{
    private const int EndRecordBytes = 22, LongestCommentBytes = ushort.MaxValue;

    /// <summary>A hash of the central directory and the end record; null: not a zip, or a zip64 one.</summary>
    public static byte[]? Hash(string path)
    {
        using FileStream file = WordDocumentFileStream.OpenShared(path);
        var tail = new byte[(int)Math.Min(file.Length, EndRecordBytes + LongestCommentBytes)];
        long tailStart = file.Length - tail.Length;
        file.Position = tailStart;
        for (int read = 0, got; read < tail.Length; read += got)
            if ((got = file.Read(tail, read, tail.Length - read)) <= 0) return null;
        for (int at = tail.Length - EndRecordBytes; at >= 0; at--)
        {
            // the end record's comment goes to the end of the file
            if (tail[at] != 'P' || tail[at + 1] != 'K' || tail[at + 2] != 5 || tail[at + 3] != 6 || at + EndRecordBytes + BitConverter.ToUInt16(tail, at + 20) != tail.Length) continue;
            uint start = BitConverter.ToUInt32(tail, at + 16);
            if (start == uint.MaxValue || start > tailStart + at) return null;
            file.Position = start;
            using var sha = SHA256.Create();
            return sha.ComputeHash(file);
        }
        return null;
    }
}
