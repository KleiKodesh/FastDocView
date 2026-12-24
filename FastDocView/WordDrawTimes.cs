using System.Diagnostics;

namespace FastDocView;

/// <summary>
/// What the calling thread has spent so far on the steps of a draw that may wait for the disk or for Windows, so that a host can name the step a slow
/// draw stood still in: the difference of two <see cref="Take"/> around it. A font look-up another thread is making counts as long as it is waited for.
/// </summary>
/// <param name="ScanMilliseconds">Making the index known as far as the blocks drawn.</param>
/// <param name="ReadMilliseconds">Reading the blocks' XML.</param>
/// <param name="FontMilliseconds">Finding fonts' files and reading their measures (the look-ups included).</param>
/// <param name="FontLookUpMilliseconds">Asking Windows which file has a font.</param>
/// <param name="FontLookUps">Fonts (a family in a style) asked for that were not known yet.</param>
/// <param name="FontFiles">Font files opened to find a font (one Windows has: none; a cloud font: its folder's), not those then read for their measures.</param>
/// <param name="SlowestFont">The font whose look-up took longest since the thread's times were last told; "" when none was asked for.</param>
public readonly record struct WordDrawTimes(double ScanMilliseconds, double ReadMilliseconds, double FontMilliseconds, double FontLookUpMilliseconds,
                                            int FontLookUps, int FontFiles, string SlowestFont)
{
    internal enum Step { Scan, Read, Font, FontLookUp }

    [ThreadStatic] private static long[]? _ticks;
    [ThreadStatic] private static int _lookUps, _files;
    [ThreadStatic] private static string? _slowest;
    [ThreadStatic] private static long _slowestTicks;

    /// <summary>The calling thread's times so far; the slowest font starts anew, so one reader at a time.</summary>
    public static WordDrawTimes Take()
    {
        long[] ticks = _ticks ??= new long[4];
        double Of(Step step) => ticks[(int)step] * 1000.0 / Stopwatch.Frequency;
        var now = new WordDrawTimes(Of(Step.Scan), Of(Step.Read), Of(Step.Font), Of(Step.FontLookUp), _lookUps, _files, _slowest ?? "");
        _slowest = null;
        _slowestTicks = 0;
        return now;
    }

    public static WordDrawTimes operator -(WordDrawTimes after, WordDrawTimes before)
        => new(after.ScanMilliseconds - before.ScanMilliseconds, after.ReadMilliseconds - before.ReadMilliseconds, after.FontMilliseconds - before.FontMilliseconds,
               after.FontLookUpMilliseconds - before.FontLookUpMilliseconds, after.FontLookUps - before.FontLookUps, after.FontFiles - before.FontFiles, after.SlowestFont);

    /// <param name="from"><see cref="Stopwatch.GetTimestamp"/> at the step's start.</param>
    internal static void Add(Step step, long from) => (_ticks ??= new long[4])[(int)step] += Stopwatch.GetTimestamp() - from;

    internal static void AddLookUp(string font, long from)
    {
        long ticks = Stopwatch.GetTimestamp() - from;
        (_ticks ??= new long[4])[(int)Step.FontLookUp] += ticks;
        _lookUps++;
        if (_slowest is not null && ticks <= _slowestTicks) return;
        _slowest = font;
        _slowestTicks = ticks;
    }

    internal static void AddSearchedFile() => _files++;
}
