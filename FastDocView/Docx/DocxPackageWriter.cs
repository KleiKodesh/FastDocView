using System.IO.Compression;
using System.Text;
using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// Writes a new .docx package from an existing one with some parts replaced (the save half of editing,
/// docs/EDITING-PLAN.md). Every part that did not change is copied as its raw compressed bytes - no
/// inflate, no deflate - so a save costs one deflate of the replaced parts plus a byte copy of the rest.
/// The replaced parts are read from a stream (the edited document.xml is streamed from its pieces, never
/// held whole) and deflated straight into the target.
///
/// Output layout (APPNOTE.TXT §4.3): <c>[Content_Types].xml</c> first, then the source's order; sizes and
/// CRC in each local header (no data descriptors, flag bit 3 clear); Zip64 records only for an entry or
/// offset that needs them (APPNOTE §4.5.3); every entry dated 1980-01-01 00:00 as Word writes them.
/// The target must be seekable: a replaced part's local header is patched once its deflate is done.
/// </summary>
public static class DocxPackageWriter
{
    private const uint LocalFileHeaderSignature = 0x04034b50;
    private const uint CentralFileHeaderSignature = 0x02014b50;
    private const uint EndOfCentralDirectorySignature = 0x06054b50;
    private const uint Zip64EndRecordSignature = 0x06064b50;
    private const uint Zip64EndLocatorSignature = 0x07064b50;
    private const ushort Zip64ExtraId = 0x0001;
    private const ushort VersionDefault = 20;
    private const ushort VersionZip64 = 45;
    private const ushort FlagUtf8Name = 0x0800;
    private const ushort DosTime1980 = 0;
    private const ushort DosDate1980 = (1 << 5) | 1;   // 1980-01-01
    private const long Zip32Limit = 0xFFFFFFFF;
    /// <summary>A replaced part this long or longer gets Zip64 sizes up front: its compressed size is unknown until written, and deflate can grow incompressible input slightly (RFC 1951 §3.2.4 stored blocks).</summary>
    private const long Zip64ReplacedPartThreshold = 0xF0000000;
    private const string ContentTypesPartName = "[Content_Types].xml";
    private const int CopyBufferSize = 1 << 16;

    private sealed record WrittenEntry(byte[] Name, ushort Flags, ushort Method, uint Crc, long CompressedSize, long UncompressedSize, long LocalHeaderOffset);

    /// <summary>
    /// Writes <paramref name="source"/>'s package to <paramref name="target"/>, with each part named in
    /// <paramref name="replacedParts"/> (zip entry name, case-insensitive, e.g. "word/document.xml") taking
    /// its content from that stream. Every replaced part must already exist in the source; its stream must
    /// know its length. <paramref name="addedParts"/> are new parts (none of them may exist), written after the others.
    /// <paramref name="removedParts"/> are left out (each must exist, and be neither replaced nor added).
    /// </summary>
    public static void Write(Stream source, Stream target, IReadOnlyDictionary<string, Stream> replacedParts,
                             IReadOnlyDictionary<string, Stream>? addedParts = null, IReadOnlyCollection<string>? removedParts = null)
    {
        if (!target.CanSeek) throw new ArgumentException("The target must be seekable.", nameof(target));
        var replacements = new Dictionary<string, Stream>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in replacedParts) replacements[pair.Key] = pair.Value;

        List<ZipEntryLocation> entries = ZipEntryLocator.EnumerateEntries(source).ToList();
        foreach (string name in replacements.Keys)
            if (!entries.Any(e => string.Equals(e.Name, name, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException($"The package has no part '{name}' to replace.");
        foreach (string name in removedParts ?? [])
        {
            if (replacements.ContainsKey(name)) throw new InvalidDataException($"The part '{name}' is both replaced and removed.");
            if (entries.RemoveAll(e => string.Equals(e.Name, name, StringComparison.OrdinalIgnoreCase)) == 0)
                throw new InvalidDataException($"The package has no part '{name}' to remove.");
        }
        int contentTypesIndex = entries.FindIndex(e => string.Equals(e.Name, ContentTypesPartName, StringComparison.OrdinalIgnoreCase));
        if (contentTypesIndex > 0)
        {
            ZipEntryLocation contentTypes = entries[contentTypesIndex];
            entries.RemoveAt(contentTypesIndex);
            entries.Insert(0, contentTypes);
        }

        long start = target.Position;
        var writer = new BinaryWriter(target, Encoding.UTF8, leaveOpen: true);
        var written = new List<WrittenEntry>(entries.Count);
        var buffer = new byte[CopyBufferSize];
        foreach (ZipEntryLocation entry in entries)
        {
            written.Add(replacements.TryGetValue(entry.Name, out Stream? content)
                ? WriteReplacedEntry(writer, target, start, entry.Name, content, buffer)
                : CopyEntry(writer, source, target, start, entry, buffer));
        }
        foreach (var added in addedParts ?? new Dictionary<string, Stream>())
        {
            if (entries.Any(e => string.Equals(e.Name, added.Key, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException($"The package has a part '{added.Key}' already.");
            written.Add(WriteReplacedEntry(writer, target, start, added.Key, added.Value, buffer));
        }
        WriteCentralDirectory(writer, target, start, written);
        writer.Flush();
    }

    private static WrittenEntry CopyEntry(BinaryWriter writer, Stream source, Stream target, long start, ZipEntryLocation entry, byte[] buffer)
    {
        byte[] name = Encoding.UTF8.GetBytes(entry.Name);
        ushort flags = NameFlags(entry.Name);
        bool zip64 = entry.CompressedSize >= Zip32Limit || entry.UncompressedSize >= Zip32Limit;
        long offset = target.Position - start;
        WriteLocalHeader(writer, name, flags, entry.CompressionMethod, entry.Crc32, entry.CompressedSize, entry.UncompressedSize, zip64);
        source.Position = entry.DataOffset;
        long remaining = entry.CompressedSize;
        while (remaining > 0)
        {
            int read = source.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
            if (read <= 0) throw new EndOfStreamException($"The package ends inside part '{entry.Name}'.");
            target.Write(buffer, 0, read);
            remaining -= read;
        }
        return new WrittenEntry(name, flags, entry.CompressionMethod, entry.Crc32, entry.CompressedSize, entry.UncompressedSize, offset);
    }

    private static WrittenEntry WriteReplacedEntry(BinaryWriter writer, Stream target, long start, string entryName, Stream content, byte[] buffer)
    {
        byte[] name = Encoding.UTF8.GetBytes(entryName);
        ushort flags = NameFlags(entryName);
        bool zip64 = content.Length >= Zip64ReplacedPartThreshold;
        long headerPosition = target.Position;
        WriteLocalHeader(writer, name, flags, ZipEntryLocation.MethodDeflate, 0, 0, 0, zip64);
        writer.Flush();
        long dataStart = target.Position;

        DocxPackageCrc32 crc = DocxPackageCrc32.Start();
        long uncompressedSize = 0;
        using (var deflate = new DeflateStream(target, CompressionLevel.Optimal, leaveOpen: true))
        {
            int read;
            while ((read = content.Read(buffer, 0, buffer.Length)) > 0)
            {
                crc.Append(buffer, 0, read);
                deflate.Write(buffer, 0, read);
                uncompressedSize += read;
            }
        }
        long dataEnd = target.Position;
        long compressedSize = dataEnd - dataStart;
        if (!zip64 && (compressedSize >= Zip32Limit || uncompressedSize >= Zip32Limit))
            throw new InvalidDataException($"Part '{entryName}' outgrew its stream's stated length.");

        target.Position = headerPosition;
        WriteLocalHeader(writer, name, flags, ZipEntryLocation.MethodDeflate, crc.Value, compressedSize, uncompressedSize, zip64);
        writer.Flush();
        target.Position = dataEnd;
        return new WrittenEntry(name, flags, ZipEntryLocation.MethodDeflate, crc.Value, compressedSize, uncompressedSize, headerPosition - start);
    }

    private static ushort NameFlags(string name) => name.Any(c => c > 0x7F) ? FlagUtf8Name : (ushort)0;

    /// <summary>APPNOTE §4.3.7; with <paramref name="zip64"/> both sizes are 0xFFFFFFFF and live in the Zip64 extra (§4.5.3).</summary>
    private static void WriteLocalHeader(BinaryWriter writer, byte[] name, ushort flags, ushort method, uint crc, long compressedSize, long uncompressedSize, bool zip64)
    {
        writer.Write(LocalFileHeaderSignature);
        writer.Write(zip64 ? VersionZip64 : VersionDefault);
        writer.Write(flags);
        writer.Write(method);
        writer.Write(DosTime1980);
        writer.Write(DosDate1980);
        writer.Write(crc);
        writer.Write(zip64 ? uint.MaxValue : (uint)compressedSize);
        writer.Write(zip64 ? uint.MaxValue : (uint)uncompressedSize);
        writer.Write((ushort)name.Length);
        writer.Write((ushort)(zip64 ? 20 : 0));
        writer.Write(name);
        if (!zip64) return;
        writer.Write(Zip64ExtraId);
        writer.Write((ushort)16);
        writer.Write(uncompressedSize);
        writer.Write(compressedSize);
    }

    /// <summary>APPNOTE §4.3.12 - §4.3.16; Zip64 end records only when a count, size or offset needs them.</summary>
    private static void WriteCentralDirectory(BinaryWriter writer, Stream target, long start, List<WrittenEntry> entries)
    {
        writer.Flush();
        long directoryOffset = target.Position - start;
        foreach (WrittenEntry entry in entries)
        {
            bool bigUncompressed = entry.UncompressedSize >= Zip32Limit;
            bool bigCompressed = entry.CompressedSize >= Zip32Limit;
            bool bigOffset = entry.LocalHeaderOffset >= Zip32Limit;
            int extraLength = (bigUncompressed ? 8 : 0) + (bigCompressed ? 8 : 0) + (bigOffset ? 8 : 0);
            bool zip64 = extraLength > 0;
            ushort version = zip64 ? VersionZip64 : VersionDefault;
            writer.Write(CentralFileHeaderSignature);
            writer.Write(version);                         // version made by (MS-DOS / FAT attributes)
            writer.Write(version);                         // version needed to extract
            writer.Write(entry.Flags);
            writer.Write(entry.Method);
            writer.Write(DosTime1980);
            writer.Write(DosDate1980);
            writer.Write(entry.Crc);
            writer.Write(bigCompressed ? uint.MaxValue : (uint)entry.CompressedSize);
            writer.Write(bigUncompressed ? uint.MaxValue : (uint)entry.UncompressedSize);
            writer.Write((ushort)entry.Name.Length);
            writer.Write((ushort)(zip64 ? 4 + extraLength : 0));
            writer.Write((ushort)0);                       // comment length
            writer.Write((ushort)0);                       // disk number start
            writer.Write((ushort)0);                       // internal attributes
            writer.Write(0u);                              // external attributes
            writer.Write(bigOffset ? uint.MaxValue : (uint)entry.LocalHeaderOffset);
            writer.Write(entry.Name);
            if (!zip64) continue;
            writer.Write(Zip64ExtraId);
            writer.Write((ushort)extraLength);
            if (bigUncompressed) writer.Write(entry.UncompressedSize);
            if (bigCompressed) writer.Write(entry.CompressedSize);
            if (bigOffset) writer.Write(entry.LocalHeaderOffset);
        }
        writer.Flush();
        long directoryEnd = target.Position - start;
        long directorySize = directoryEnd - directoryOffset;
        bool zip64End = entries.Count >= 0xFFFF || directorySize >= Zip32Limit || directoryOffset >= Zip32Limit;
        if (zip64End)
        {
            writer.Write(Zip64EndRecordSignature);
            writer.Write(44L);                             // size of the record after this field
            writer.Write(VersionZip64);
            writer.Write(VersionZip64);
            writer.Write(0u);                              // this disk
            writer.Write(0u);                              // disk with the central directory
            writer.Write((long)entries.Count);
            writer.Write((long)entries.Count);
            writer.Write(directorySize);
            writer.Write(directoryOffset);
            writer.Write(Zip64EndLocatorSignature);
            writer.Write(0u);                              // disk with the Zip64 end record
            writer.Write(directoryEnd);
            writer.Write(1u);                              // total disks
        }
        writer.Write(EndOfCentralDirectorySignature);
        writer.Write((ushort)0);
        writer.Write((ushort)0);
        writer.Write(zip64End ? ushort.MaxValue : (ushort)entries.Count);
        writer.Write(zip64End ? ushort.MaxValue : (ushort)entries.Count);
        writer.Write(zip64End ? uint.MaxValue : (uint)directorySize);
        writer.Write(zip64End ? uint.MaxValue : (uint)directoryOffset);
        writer.Write((ushort)0);                           // comment length
    }
}
