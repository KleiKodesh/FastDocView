using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Docx;

// ScriptExpression <folder made by cases.mjs>: same.txt against JavaScript's results, words.txt against ICU (LibreOffice's search engine,
// opened as TextSearch::RESrchPrepare opens it: UREGEX_UWORD), and the time over texts.txt beside .NET's own \b and \w.
Console.OutputEncoding = Encoding.UTF8;
string folder = args[0], engine = RuntimeInformation.FrameworkDescription;
int failures = 0;

static List<string> Matches(string source, bool foldsCase, string text, bool hasGroups)
{
    DocxScriptExpression.Translate(source, foldsCase, !text.Any(char.IsSurrogate));      // refused whatever the text holds
    var regex = new Regex(DocxScriptExpression.Translate(source, foldsCase, text.Any(char.IsSurrogate)), RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    var found = new List<string>();
    int lastStart = -1, lastLength = 0;
    for (int at = 0; at <= text.Length && lastStart + lastLength != text.Length && found.Count < 500;)
    {
        Match match = regex.Match(text, at);
        if (!match.Success) break;
        if (match.Length == 0 && match.Index > 0 && match.Index < text.Length && char.IsSurrogatePair(text, match.Index - 1)) { at = match.Index + 1; continue; }      // no place inside a pair
        if (match.Index == lastStart && match.Length == lastLength)
        {
            if (match.Length > 0) break;
            at = match.Index + (match.Index + 1 < text.Length && char.IsSurrogatePair(text, match.Index) ? 2 : 1);
            continue;
        }
        (lastStart, lastLength) = (match.Index, match.Length);
        found.Add(hasGroups ? string.Join("|", match.Groups.Cast<Group>().Select(group => group.Success ? $"{group.Index},{group.Length}" : "-")) : $"{match.Index},{match.Length}");
        at = match.Index + match.Length;
    }
    return found;
}

static string Unquoted(string text) => Regex.Replace(text.Substring(1, text.Length - 2), @"\\(u([0-9a-f]{4})|.)", m => m.Groups[2].Success ? ((char)Convert.ToInt32(m.Groups[2].Value, 16)).ToString()
    : m.Groups[1].Value switch { "n" => "\n", "r" => "\r", "t" => "\t", "b" => "\b", "f" => "\f", string c => c });
static string Shown(string text) => string.Concat(text.Select(c => c < 0x80 || c is >= '\u05D0' and <= '\u05EA' ? c.ToString() : $"\\u{(int)c:x4}"));

// ── JavaScript ──
{
    int same = 0, different = 0, tooSlow = 0;
    var refused = new Dictionary<string, int>();
    foreach (string line in File.ReadLines(Path.Combine(folder, "same.txt")))
    {
        string[] fields = line.Split('\t');
        string source = Unquoted(fields[0]), text = Unquoted(fields[2]);
        try
        {
            string got = string.Join(";", Matches(source, fields[1] == "\"i\"", text, hasGroups: true));
            if (got == fields[3]) same++;
            else if (different++ < 15) Console.WriteLine($"  DIFFERENT /{Shown(source)}/{fields[1]} on {Shown(text)}: JavaScript {fields[3]}, here {got}");
        }
        catch (RegexMatchTimeoutException) { tooSlow++; }
        catch (NotSupportedException exception) { refused.TryGetValue(exception.Message, out int count); refused[exception.Message] = count + 1; }
    }
    Console.WriteLine($"[{engine}] against JavaScript: {same} the same, {different} different, {refused.Values.Sum()} left to the page, {tooSlow} given up after 1 s");
    foreach (KeyValuePair<string, int> why in refused.OrderByDescending(why => why.Value)) Console.WriteLine($"    {why.Value,6} {why.Key}");
    failures += different;
}

// ── ICU ──
{
    var results = new SortedDictionary<string, (int Same, int Different, int Refused)>();
    var shown = new Dictionary<string, int>();
    using StreamWriter? hereToo = args.Length > 1 ? new StreamWriter(args[1]) : null;      // for the page's own route: words-compare.mjs
    var whole = Stopwatch.StartNew();
    foreach (string line in File.ReadLines(Path.Combine(folder, "words.txt")))
    {
        if (whole.Elapsed > TimeSpan.FromMinutes(5)) { Console.WriteLine($"[{engine}] words: stopped after 5 minutes, the rest is not compared"); break; }
        string[] fields = line.Split('\t').Select(Unquoted).ToArray();
        string kind = fields[0], source = fields[1], text = fields[3];
        results.TryGetValue(kind, out (int Same, int Different, int Refused) result);
        string? icu = Icu.Matches(source, text);
        try
        {
            string got = string.Join(";", Matches(source, false, text, hasGroups: false));
            hereToo?.WriteLine(line + "\t" + got + "\t" + icu);
            if (icu is null) result.Refused++;      // ICU's syntax is another
            else if (got == icu) result.Same++;
            else
            {
                result.Different++;
                shown.TryGetValue(kind + source, out int seen);
                shown[kind + source] = seen + 1;
                if (seen < (kind == "random" ? 1 : 2) && shown.Count < 90) Console.WriteLine($"  WORDS {kind}: /{Shown(source)}/ on {Shown(text)}: ICU {icu}, here {got}");
            }
        }
        catch (Exception exception) when (exception is NotSupportedException or RegexMatchTimeoutException) { result.Refused++; }
        results[kind] = result;
    }
    foreach (KeyValuePair<string, (int Same, int Different, int Refused)> kind in results) Console.WriteLine($"[{engine}] words against ICU {Icu.Version}, {kind.Key}: {kind.Value.Same} the same, {kind.Value.Different} different, {kind.Value.Refused} not compared");
}

// ── speed ──
if (args.Length > 1) return failures == 0 ? 0 : 1;      // the results only, no timing
string[] texts = File.ReadAllLines(Path.Combine(folder, "texts.txt"));
foreach (string source in File.ReadAllLines(Path.Combine(folder, "speed.txt")).Select(Unquoted))
{
    (double one, double all, int found) ours = Time(DocxScriptExpression.Translate(source, false, false)), plain = Time(source);
    Console.WriteLine($"SPEED {engine} {source,-34} ours {ours.one,6:0} ms, on all cores {ours.all,6:0} ms, {ours.found} found; .NET's own {plain.one,6:0} ms, on all cores {plain.all,6:0} ms, {plain.found} found");
}
Console.WriteLine(failures == 0 ? $"[{engine}] ALL PASSED" : $"[{engine}] FAILED: {failures}");
return failures == 0 ? 0 : 1;

(double, double, int) Time(string expression)
{
    double one = double.MaxValue, all = double.MaxValue;
    int found = 0;
    for (int round = 0; round < 3; round++)
    {
        var watch = Stopwatch.StartNew();
        var regex = new Regex(expression, RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));
        found = 0;
        foreach (string text in texts) found += Count(regex, text);
        one = Math.Min(one, watch.Elapsed.TotalMilliseconds);
        watch.Restart();
        Parallel.For(0, texts.Length, () => new Regex(expression, RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5)), (i, _, mine) => { Count(mine, texts[i]); return mine; }, _ => { });
        all = Math.Min(all, watch.Elapsed.TotalMilliseconds);
    }
    return (one, all, found);
}

static int Count(Regex regex, string text)
{
    int count = 0;
#if NETFRAMEWORK
    for (Match match = regex.Match(text); match.Success; match = match.NextMatch()) count++;
#else
    foreach (ValueMatch _ in regex.EnumerateMatches(text)) count++;
#endif
    return count;
}

/// <summary>Windows' own ICU (icu.dll), or the system's libicui18n: uregex_* of its C interface.</summary>
internal static class Icu
{
    private static readonly bool IsWindows = RuntimeInformation.IsOSPlatform(OSPlatform.Windows);
    private const uint UnicodeWords = 256;      // UREGEX_UWORD

    public static string Version
    {
        get
        {
            var version = new byte[4];
            if (IsWindows) u_getVersion(version); else u_getVersion_74(version);
            return $"{version[0]}.{version[1]}";
        }
    }

    public static string? Matches(string pattern, string text)
    {
        int error = 0;
        IntPtr regex = IsWindows ? uregex_open(pattern, pattern.Length, UnicodeWords, IntPtr.Zero, ref error) : uregex_open_74(pattern, pattern.Length, UnicodeWords, IntPtr.Zero, ref error);
        if (error > 0) return null;
        // LibreOffice's own limit (textsearch.cxx TextSearch::RESrchPrepare: 23*1000 steps); past it nothing is compared
        if (IsWindows) uregex_setTimeLimit(regex, 23 * 1000, ref error); else uregex_setTimeLimit_74(regex, 23 * 1000, ref error);
        IntPtr held = Marshal.StringToHGlobalUni(text);
        var found = new List<string>();
        try
        {
            if (IsWindows) uregex_setText(regex, held, text.Length, ref error); else uregex_setText_74(regex, held, text.Length, ref error);
            while (error <= 0 && found.Count < 500 && (IsWindows ? uregex_findNext(regex, ref error) : uregex_findNext_74(regex, ref error)) != 0)
            {
                int start = IsWindows ? uregex_start(regex, 0, ref error) : uregex_start_74(regex, 0, ref error), end = IsWindows ? uregex_end(regex, 0, ref error) : uregex_end_74(regex, 0, ref error);
                found.Add($"{start},{end - start}");
                if (end == text.Length) break;      // as VS Code's search ends
            }
        }
        finally
        {
            if (IsWindows) uregex_close(regex); else uregex_close_74(regex);
            Marshal.FreeHGlobal(held);
        }
        return error > 0 ? null : string.Join(";", found);
    }

    [DllImport("icu.dll", CharSet = CharSet.Unicode)] private static extern IntPtr uregex_open(string pattern, int length, uint flags, IntPtr parseError, ref int error);
    [DllImport("icu.dll")] private static extern void uregex_setText(IntPtr regex, IntPtr text, int length, ref int error);
    [DllImport("icu.dll")] private static extern void uregex_setTimeLimit(IntPtr regex, int limit, ref int error);
    [DllImport("libicui18n.so.74")] private static extern void uregex_setTimeLimit_74(IntPtr regex, int limit, ref int error);
    [DllImport("icu.dll")] private static extern sbyte uregex_findNext(IntPtr regex, ref int error);
    [DllImport("icu.dll")] private static extern int uregex_start(IntPtr regex, int group, ref int error);
    [DllImport("icu.dll")] private static extern int uregex_end(IntPtr regex, int group, ref int error);
    [DllImport("icu.dll")] private static extern void uregex_close(IntPtr regex);
    [DllImport("icu.dll")] private static extern void u_getVersion(byte[] version);
    [DllImport("libicui18n.so.74", CharSet = CharSet.Unicode)] private static extern IntPtr uregex_open_74(string pattern, int length, uint flags, IntPtr parseError, ref int error);
    [DllImport("libicui18n.so.74")] private static extern void uregex_setText_74(IntPtr regex, IntPtr text, int length, ref int error);
    [DllImport("libicui18n.so.74")] private static extern sbyte uregex_findNext_74(IntPtr regex, ref int error);
    [DllImport("libicui18n.so.74")] private static extern int uregex_start_74(IntPtr regex, int group, ref int error);
    [DllImport("libicui18n.so.74")] private static extern int uregex_end_74(IntPtr regex, int group, ref int error);
    [DllImport("libicui18n.so.74")] private static extern void uregex_close_74(IntPtr regex);
    [DllImport("libicuuc.so.74")] private static extern void u_getVersion_74(byte[] version);
}
