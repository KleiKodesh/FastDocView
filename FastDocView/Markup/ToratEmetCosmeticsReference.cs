using System.Collections.Concurrent;
using System.Text;

namespace FastDocView.Markup;

/// <summary>
/// "CosmeticsType==760": the book takes the display rules of the book whose UniqueId is 760 (about 1,000 library books do this,
/// e.g. Exodus takes Genesis's #nik=1, Onkelos its bracket rules). The program resolves the id library-wide; the referenced book is
/// in practice in the same folder, a sibling folder or a cousin folder, so this looks there, nearest first, reading only line 1 of
/// each file. Chains (a referenced book that itself references) are followed a few steps. Resolved once when the index is built:
/// the head stores the resolved value.
/// </summary>
public static class ToratEmetCosmeticsReference
{
    private const int LineBytes = 8192, MaxChain = 4, MaxLevelsUp = 3;
    private static readonly ConcurrentDictionary<string, Dictionary<string, string>> FolderIds = new(StringComparer.OrdinalIgnoreCase);

    public static ToratEmetHead Resolve(ToratEmetHead head, string? filePath, Encoding encoding)
    {
        string? value = head.Get("CosmeticsType");
        if (string.IsNullOrEmpty(filePath) || !IsReference(value)) return head;
        string? resolved = value;
        for (int step = 0; step < MaxChain && IsReference(resolved); step++)
            resolved = Find(resolved!.Trim().Substring(1).Trim(), filePath!, encoding);
        if (resolved is null || IsReference(resolved)) return head;
        var pairs = head.Metadata.Select(p => string.Equals(p.Key, "CosmeticsType", StringComparison.OrdinalIgnoreCase) ? new KeyValuePair<string, string>(p.Key, resolved) : p).ToList();
        return new ToratEmetHead(head.HeadEndOffset, pairs, head.Notes);
    }

    private static bool IsReference(string? value) => value is { } v && v.Trim().Length > 1 && v.Trim()[0] == '=' && v.Trim().Skip(1).All(c => c >= '0' && c <= '9');

    private static string? Find(string id, string filePath, Encoding encoding)
    {
        string? folder = Path.GetDirectoryName(Path.GetFullPath(filePath));
        string? searched = null;
        for (int up = 0; up <= MaxLevelsUp && folder is not null; up++, folder = Path.GetDirectoryName(folder))
        {
            // nearest first: this folder, then each folder below it down to the depth we climbed (skipping the one already searched)
            foreach (string directory in FoldersBelow(folder, up, searched))
                if (Ids(directory, encoding).TryGetValue(id, out string? cosmetics)) return cosmetics;
            searched = folder;
        }
        return null;
    }

    private static IEnumerable<string> FoldersBelow(string root, int depth, string? skip)
    {
        var level = new List<string> { root };
        for (int d = 0; d <= depth && level.Count > 0; d++)
        {
            foreach (string folder in level) yield return folder;
            if (d == depth) break;
            var next = new List<string>();
            foreach (string folder in level)
                try { next.AddRange(Directory.EnumerateDirectories(folder).Where(f => skip is null || !string.Equals(f, skip, StringComparison.OrdinalIgnoreCase)).OrderBy(f => f, StringComparer.OrdinalIgnoreCase)); }
                catch (IOException) { } catch (UnauthorizedAccessException) { }
            level = next;
        }
    }

    /// <summary>UniqueId -> CosmeticsType of the .txt books in one folder (line 1 only), cached per folder.</summary>
    private static Dictionary<string, string> Ids(string folder, Encoding encoding) => FolderIds.GetOrAdd(folder, f =>
    {
        var ids = new Dictionary<string, string>(StringComparer.Ordinal);
        IEnumerable<string> files;
        try { files = Directory.EnumerateFiles(f, "*.txt").ToArray(); } catch (IOException) { return ids; } catch (UnauthorizedAccessException) { return ids; }
        byte[] buffer = new byte[LineBytes];
        foreach (string file in files)
        {
            try
            {
                using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1, FileOptions.None);
                int read = 0, chunk;
                while (read < buffer.Length && (chunk = stream.Read(buffer, read, buffer.Length - read)) > 0) read += chunk;
                if (read == 0 || buffer[0] != (byte)'&') continue;
                int end = buffer.AsSpan(0, read).IndexOfAny((byte)'\r', (byte)'\n');
                var pairs = ToratEmetFormat.ParseKeyValueLine(encoding.GetString(buffer, 0, end < 0 ? read : end));
                string? uid = null, cosmetics = null;
                foreach (var pair in pairs)
                {
                    if (string.Equals(pair.Key, "UniqueId", StringComparison.OrdinalIgnoreCase)) uid = pair.Value.Trim();
                    else if (string.Equals(pair.Key, "CosmeticsType", StringComparison.OrdinalIgnoreCase)) cosmetics = pair.Value;
                }
                if (!string.IsNullOrEmpty(uid) && !ids.ContainsKey(uid!)) ids[uid!] = cosmetics ?? "";
            }
            catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        return ids;
    });
}
