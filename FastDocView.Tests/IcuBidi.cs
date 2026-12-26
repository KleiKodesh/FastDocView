using System.Runtime.InteropServices;

namespace FastDocView.Tests;

/// <summary>The system's ICU, whose ubidi_setPara LibreOffice asks (writerwordglue.cxx GetPseudoCharRuns): the tests' reference for <see cref="Html.UnicodeBidi"/>.</summary>
internal sealed class IcuBidi
{
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)] private delegate nint OpenBidi();
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)] private delegate void SetPara(nint bidi, nint text, int length, byte level, nint embeddings, ref int error);
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)] private delegate nint GetLevels(nint bidi, ref int error);
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)] private delegate void CloseBidi(nint bidi);

    private readonly OpenBidi _open;
    private readonly SetPara _setPara;
    private readonly GetLevels _getLevels;
    private readonly CloseBidi _close;

    private IcuBidi(nint library, string suffix)
    {
        T Of<T>(string name) where T : Delegate => Marshal.GetDelegateForFunctionPointer<T>(NativeLibrary.GetExport(library, name + suffix));
        (_open, _setPara, _getLevels, _close) = (Of<OpenBidi>("ubidi_open"), Of<SetPara>("ubidi_setPara"), Of<GetLevels>("ubidi_getLevels"), Of<CloseBidi>("ubidi_close"));
    }

    /// <summary>Windows 10's icu.dll, or Linux's libicuuc of any version; null: none.</summary>
    public static IcuBidi? Find()
    {
        foreach (string name in new[] { "icu.dll", "icuuc.dll" })
            if (OperatingSystem.IsWindows() && NativeLibrary.TryLoad(name, out nint library) && NativeLibrary.TryGetExport(library, "ubidi_setPara", out _)) return new IcuBidi(library, "");
        for (int version = 90; version >= 60 && OperatingSystem.IsLinux(); version--)
            if (NativeLibrary.TryLoad($"libicuuc.so.{version}", out nint library) && NativeLibrary.TryGetExport(library, $"ubidi_setPara_{version}", out _)) return new IcuBidi(library, $"_{version}");
        return null;
    }

    /// <summary>A level as one character: 0-9, then A and on.</summary>
    public static char Digit(byte level) => (char)(level < 10 ? '0' + level : 'A' + level - 10);

    /// <summary>Each unit's level, one digit each.</summary>
    public string Levels(string text, bool isRightToLeft)
    {
        nint bidi = _open(), chars = Marshal.StringToHGlobalUni(text);
        try
        {
            int error = 0;
            _setPara(bidi, chars, text.Length, isRightToLeft ? (byte)1 : (byte)0, 0, ref error);
            nint levels = _getLevels(bidi, ref error);
            if (error > 0) throw new InvalidOperationException($"ICU: error {error}.");
            return string.Concat(Enumerable.Range(0, text.Length).Select(i => Digit(Marshal.ReadByte(levels, i))));
        }
        finally { _close(bidi); Marshal.FreeHGlobal(chars); }
    }
}
