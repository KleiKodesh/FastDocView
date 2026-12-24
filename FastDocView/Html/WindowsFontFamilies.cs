using System.Runtime.InteropServices;

namespace FastDocView.Html;

/// <summary>
/// Whether Windows has a font family, and the file of its face: asked of DirectWrite's system font collection, which the Windows font cache
/// service keeps, so no font file is opened. LibreOffice lists the installed fonts from it (vcl/win/gdi/salfont.cxx ImplEnumDWriteSystemFonts,
/// ImplEnumDWriteCollection), and a browser finds a family in it (Skia, SkFontMgr_win_dw.cpp onMatchFamily: FindFamilyName; not there = no
/// typeface). Asked here through the GDI names (IDWriteGdiInterop.CreateFontFromLOGFONT; LibreOffice maps its faces to them with ConvertFontToLOGFONT):
/// a docx names its fonts by those. Called through the interfaces' tables (dwrite.h), which needs no COM support of the runtime
/// (the service is compiled ahead of time). Not on Windows: nothing is installed.
/// </summary>
internal static unsafe class WindowsFontFamilies
{
    private const int LongestName = 31;      // LF_FACESIZE without its closing zero

    /// <summary>IDWriteGdiInterop, for the life of the process (a shared factory's objects may be used by any thread); zero: no DirectWrite here.</summary>
    private static readonly Lazy<IntPtr> GdiInterop = new(OpenGdiInterop, LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>The file and face Windows draws a family's style with (no such style: the face it makes it from); null when the family is not installed.</summary>
    public static (string Path, int Face)? Find(string family, bool bold, bool italic)
    {
        if (family.Length is 0 or > LongestName || GdiInterop.Value == IntPtr.Zero) return null;
        LogFont wanted = default;
        wanted.Height = -12;
        wanted.Weight = bold ? 700 : 400;
        wanted.Italic = italic ? (byte)1 : (byte)0;
        wanted.CharSet = 1;      // DEFAULT_CHARSET
        for (int i = 0; i < family.Length; i++) wanted.FaceName[i] = family[i];

        IntPtr font = IntPtr.Zero, face = IntPtr.Zero, file = IntPtr.Zero, loader = IntPtr.Zero, localLoader = IntPtr.Zero;
        try
        {
            // IDWriteGdiInterop::CreateFontFromLOGFONT: DWRITE_E_NOFONT when the family is not installed
            if (((delegate* unmanaged[Stdcall]<IntPtr, LogFont*, IntPtr*, int>)Method(GdiInterop.Value, 3))(GdiInterop.Value, &wanted, &font) < 0) return null;
            // IDWriteFont::CreateFontFace, IDWriteFontFace::GetIndex, GetFiles (a face of one file: every OpenType face)
            if (((delegate* unmanaged[Stdcall]<IntPtr, IntPtr*, int>)Method(font, 13))(font, &face) < 0) return null;
            int index = (int)((delegate* unmanaged[Stdcall]<IntPtr, uint>)Method(face, 5))(face);
            uint count = 1;
            if (((delegate* unmanaged[Stdcall]<IntPtr, uint*, IntPtr*, int>)Method(face, 4))(face, &count, &file) < 0 || count != 1) return null;
            // IDWriteFontFile::GetReferenceKey, GetLoader; IDWriteLocalFontFileLoader::GetFilePathLengthFromKey, GetFilePathFromKey
            void* key;
            uint keySize, length;
            if (((delegate* unmanaged[Stdcall]<IntPtr, void**, uint*, int>)Method(file, 3))(file, &key, &keySize) < 0) return null;
            if (((delegate* unmanaged[Stdcall]<IntPtr, IntPtr*, int>)Method(file, 4))(file, &loader) < 0) return null;
            Guid local = new("b2d9f3ec-c9fe-4a11-a2ec-d86208f7c0a2");
            if (((delegate* unmanaged[Stdcall]<IntPtr, Guid*, IntPtr*, int>)Method(loader, 0))(loader, &local, &localLoader) < 0) return null;
            if (((delegate* unmanaged[Stdcall]<IntPtr, void*, uint, uint*, int>)Method(localLoader, 4))(localLoader, key, keySize, &length) < 0 || length > 32767) return null;
            var path = new char[length + 1];
            fixed (char* at = path)
                if (((delegate* unmanaged[Stdcall]<IntPtr, void*, uint, char*, uint, int>)Method(localLoader, 5))(localLoader, key, keySize, at, length + 1) < 0) return null;
            return (new string(path, 0, (int)length), index);
        }
        finally
        {
            Release(localLoader);
            Release(loader);
            Release(file);
            Release(face);
            Release(font);
        }
    }

    private static IntPtr OpenGdiInterop()
    {
        if (Environment.OSVersion.Platform != PlatformID.Win32NT) return IntPtr.Zero;
        IntPtr factory = IntPtr.Zero, interop = IntPtr.Zero;
        try
        {
            Guid id = new("b859ee5a-d838-4b5b-a2e8-1adc7d93db48");      // IDWriteFactory
            if (DWriteCreateFactory(0, &id, &factory) < 0) return IntPtr.Zero;
            // IDWriteFactory::GetGdiInterop
            return ((delegate* unmanaged[Stdcall]<IntPtr, IntPtr*, int>)Method(factory, 17))(factory, &interop) < 0 ? IntPtr.Zero : interop;
        }
        catch (Exception exception) when (exception is DllNotFoundException or EntryPointNotFoundException) { return IntPtr.Zero; }
        finally { Release(factory); }
    }

    /// <summary>An interface's method by its place in the table (0 to 2 are IUnknown's).</summary>
    private static void* Method(IntPtr instance, int place) => (*(void***)instance)[place];

    private static void Release(IntPtr instance)
    {
        if (instance != IntPtr.Zero) ((delegate* unmanaged[Stdcall]<IntPtr, uint>)Method(instance, 2))(instance);
    }

    [DllImport("dwrite.dll", ExactSpelling = true)]
    private static extern int DWriteCreateFactory(int factoryType, Guid* interfaceId, IntPtr* factory);

#pragma warning disable CS0649      // Windows reads them all; those not set here are 0: its own choice
    /// <summary>LOGFONTW.</summary>
    [StructLayout(LayoutKind.Sequential)]
    private struct LogFont
    {
        public int Height, Width, Escapement, Orientation, Weight;
        public byte Italic, Underline, StrikeOut, CharSet, OutPrecision, ClipPrecision, Quality, PitchAndFamily;
        public fixed char FaceName[LongestName + 1];
    }
#pragma warning restore CS0649
}
