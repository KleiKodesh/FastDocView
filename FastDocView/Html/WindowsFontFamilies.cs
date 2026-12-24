using System.Runtime.InteropServices;

namespace FastDocView.Html;

/// <summary>
/// Whether Windows has a font family, and the file of its face: asked of DirectWrite's system font collection, which the Windows font cache
/// service keeps, so no font file is opened. LibreOffice lists the installed fonts from it (vcl/win/gdi/salfont.cxx ImplEnumDWriteSystemFonts,
/// ImplEnumDWriteCollection), and a browser finds a family in it (Skia, SkFontMgr_win_dw.cpp onMatchFamily: FindFamilyName; not there = no
/// typeface). The GDI names come first here, and that is Windows' rule, not LibreOffice's: Word names its fonts by them ("Yu Gothic Light", one weight as a
/// family of its own), and IDWriteGdiInterop.CreateFontFromLOGFONT finds them, short full names ("Arial Bold Italic") too. LibreOffice looks for a name
/// among the families it listed, then by its parts (PhysicalFontCollection.cxx FindFontFamily). What GDI does not find is looked for in the collection
/// LibreOffice asks for (families as the font's author groups them: "Segoe UI Variable"). GDI is asked with the
/// first 31 letters of a longer name, as Word does.
/// A font installed while the program runs is found by its next start (<see cref="WordFontFile"/> keeps each answer).
/// Called through the interfaces' tables, which needs no COM support of the runtime (the service is compiled ahead of time);
/// the places and ids compared with Microsoft's dwrite.h to dwrite_3.h (microsoft/win32metadata, RecompiledIdlHeaders/um, 2026-12-24).
/// Not on Windows: nothing is installed.
/// </summary>
internal static unsafe class WindowsFontFamilies
{
    private const int LongestName = 31;      // LF_FACESIZE without its closing zero

    /// <summary>IDWriteGdiInterop and IDWriteFontCollection, for the life of the process (a shared factory's objects may be used by any thread); zero: no DirectWrite here.</summary>
    private static readonly Lazy<(IntPtr GdiInterop, IntPtr Collection)> Windows = new(Open, LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>
    /// Has DirectWrite started beside whoever calls, once a process: its first use may wait for the font cache service, and a document's first draw
    /// asks under the document's lock. Called where a host makes its document set, before any document (LibreOffice lists the fonts at its start), and at
    /// an open without one. A draw that comes before it is done waits for the rest. The measures of Word's equation font come with it: finding and reading
    /// that file is the dearest look-up a draw makes (77 ms, a cold GitHub machine), and every equation asks for it.
    /// </summary>
    public static void Begin()
    {
        if (Interlocked.Exchange(ref _isBegun, 1) == 0) _ = Task.Run(() =>
        {
            WordFontFile.Find("Times New Roman");      // (Word's own default font)
            WordMathFontReader.LineHeight("Cambria Math");
            WordMathFontReader.Variants("Cambria Math");
        });
    }
    private static int _isBegun;

    /// <summary>The file and face Windows draws a family's style with (no such style: the face it makes it from); null when the family is not installed.</summary>
    public static (string Path, int Face)? Find(string family, bool bold, bool italic)
    {
        if (family.Length == 0 || Windows.Value.Collection == IntPtr.Zero) return null;
        IntPtr font = ByGdiName(family, bold, italic);
        if (font == IntPtr.Zero) font = ByFamilyName(family, bold, italic);
        return font == IntPtr.Zero ? null : FileOf(font);
    }

    /// <summary>
    /// An IDWriteFont, to be released; zero: no such family. Of a longer name its first 31 letters count, as Word cuts it when it opens the file
    /// (scripts/word-font-name-probe.ps1: "Segoe UI Variable Display Semibold" is "Segoe UI Variable Display Semib", and drawn with that font).
    /// </summary>
    private static IntPtr ByGdiName(string family, bool bold, bool italic)
    {
        LogFont wanted = default;
        wanted.Height = -12;
        wanted.Weight = bold ? 700 : 400;
        wanted.Italic = italic ? (byte)1 : (byte)0;
        wanted.CharSet = 1;      // DEFAULT_CHARSET
        for (int i = 0; i < Math.Min(family.Length, LongestName); i++) wanted.FaceName[i] = family[i];
        IntPtr interop = Windows.Value.GdiInterop, font = IntPtr.Zero;
        // IDWriteGdiInterop::CreateFontFromLOGFONT: DWRITE_E_NOFONT when the family is not installed
        return ((delegate* unmanaged[Stdcall]<IntPtr, LogFont*, IntPtr*, int>)Method(interop, 3))(interop, &wanted, &font) < 0 ? IntPtr.Zero : font;
    }

    /// <summary>An IDWriteFont, to be released; zero: no such family.</summary>
    private static IntPtr ByFamilyName(string name, bool bold, bool italic)
    {
        IntPtr collection = Windows.Value.Collection, family = IntPtr.Zero, font = IntPtr.Zero;
        uint index;
        int isThere;
        // IDWriteFontCollection::FindFamilyName, GetFontFamily
        fixed (char* at = name)
            if (((delegate* unmanaged[Stdcall]<IntPtr, char*, uint*, int*, int>)Method(collection, 5))(collection, at, &index, &isThere) < 0 || isThere == 0) return IntPtr.Zero;
        if (((delegate* unmanaged[Stdcall]<IntPtr, uint, IntPtr*, int>)Method(collection, 4))(collection, index, &family) < 0) return IntPtr.Zero;
        try
        {
            // IDWriteFontFamily::GetFirstMatchingFont, after IDWriteFontList's three and GetFamilyNames (normal stretch 5; style: normal 0, italic 2)
            return ((delegate* unmanaged[Stdcall]<IntPtr, int, int, int, IntPtr*, int>)Method(family, 7))(family, bold ? 700 : 400, 5, italic ? 2 : 0, &font) < 0 ? IntPtr.Zero : font;
        }
        finally { Release(family); }
    }

    /// <param name="font">Released here.</param>
    private static (string Path, int Face)? FileOf(IntPtr font)
    {
        IntPtr face = IntPtr.Zero, file = IntPtr.Zero, loader = IntPtr.Zero, localLoader = IntPtr.Zero;
        try
        {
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

    private static (IntPtr GdiInterop, IntPtr Collection) Open()
    {
        if (Environment.OSVersion.Platform != PlatformID.Win32NT) return default;
        IntPtr factory = IntPtr.Zero, factory6 = IntPtr.Zero, interop = IntPtr.Zero, collection = IntPtr.Zero;
        bool isOpen = false;
        try
        {
            Guid id = new("b859ee5a-d838-4b5b-a2e8-1adc7d93db48");      // IDWriteFactory
            if (DWriteCreateFactory(0, &id, &factory) < 0) return default;
            // IDWriteFactory::GetGdiInterop, GetSystemFontCollection
            if (((delegate* unmanaged[Stdcall]<IntPtr, IntPtr*, int>)Method(factory, 17))(factory, &interop) < 0) return default;
            // as LibreOffice: IDWriteFactory6::GetSystemFontCollection (Windows 10 1803), includeDownloadableFonts false, DWRITE_FONT_FAMILY_MODEL_TYPOGRAPHIC
            Guid newer = new("f3744d80-21f7-42eb-b35d-995bc72fc223");
            isOpen = ((delegate* unmanaged[Stdcall]<IntPtr, Guid*, IntPtr*, int>)Method(factory, 0))(factory, &newer, &factory6) >= 0
                && ((delegate* unmanaged[Stdcall]<IntPtr, int, int, IntPtr*, int>)Method(factory6, 51))(factory6, 0, 0, &collection) >= 0
                || ((delegate* unmanaged[Stdcall]<IntPtr, IntPtr*, int, int>)Method(factory, 3))(factory, &collection, 0) >= 0;
            return isOpen ? (interop, collection) : default;
        }
        catch (Exception exception) when (exception is DllNotFoundException or EntryPointNotFoundException) { return default; }
        finally
        {
            if (!isOpen) Release(interop);
            Release(factory6);
            Release(factory);
        }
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
