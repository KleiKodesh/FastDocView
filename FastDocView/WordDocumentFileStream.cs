namespace FastDocView;

/// <summary>
/// Read-only access to a document file that never gets in Word's way.
///   • Every open shares read, write and delete (<see cref="OpenShared"/>), so Word can open the
///     file for editing and save it — including its "write a temp file, rename over the original"
///     save — while we read it.
///   • A <see cref="WordDocumentFileStream"/> holds the OS handle only while it is being read:
///     the document calls <see cref="Release"/> after each window, so between windows the file is
///     not open at all. The next read reopens it transparently at the same position.
///   • <see cref="HasSourceChanged"/> compares the file's current size and write time with the ones
///     seen at open, so a host can tell that Word saved a new version and reopen (re-index) it.
/// </summary>
public sealed class WordDocumentFileStream : Stream
{
    private const int BufferSize = 1 << 16;

    private readonly long _lengthAtOpen;
    private long _lastWriteTicksAtOpen;
    private FileStream? _file;
    private long _position;

    public string Path { get; }

    /// <summary>The file whose change <see cref="HasSourceChanged"/> reports: <see cref="Path"/>, or the document a translated copy was made from.</summary>
    public string WatchedPath { get; }

    // process-wide counters (tests measure what a window, search or notes page costs in file opens, reads and stats)
    private static long _processOpenCount, _processBytesRead, _processSourceChecks;
    public static long ProcessOpenCount => Interlocked.Read(ref _processOpenCount);
    public static long ProcessBytesRead => Interlocked.Read(ref _processBytesRead);
    public static long ProcessSourceChecks => Interlocked.Read(ref _processSourceChecks);

    /// <summary>Opens a file for reading while letting any other process read, write, rename or delete it.</summary>
    public static FileStream OpenShared(string path)
    {
        var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, BufferSize);
        Interlocked.Increment(ref _processOpenCount);
        return file;
    }

    public WordDocumentFileStream(string path, string? watchedPath = null)
    {
        Path = path;
        WatchedPath = watchedPath ?? path;
        var info = new FileInfo(path);
        if (!info.Exists) throw new FileNotFoundException("Document not found.", path);
        _length = info.Length;
        var watched = WatchedPath == path ? info : new FileInfo(WatchedPath);
        if (!watched.Exists) throw new FileNotFoundException("Document not found.", WatchedPath);
        _lengthAtOpen = watched.Length;
        _lastWriteTicksAtOpen = watched.LastWriteTimeUtc.Ticks;
    }

    private readonly long _length;

    /// <summary>True when the file on disk is no longer the version this stream was opened on (or is gone).</summary>
    public bool HasSourceChanged
    {
        get
        {
            Interlocked.Increment(ref _processSourceChecks);
            var info = new FileInfo(WatchedPath);
            if (!info.Exists || info.Length != _lengthAtOpen) return true;
            long ticks = info.LastWriteTimeUtc.Ticks;
            return ticks != _lastWriteTicksAtOpen && !(IsWrittenAgainAsItWas?.Invoke(ticks) ?? false);
        }
    }

    /// <summary>Asked when the file has another write time (told) and its length: whether it is the same all the same (a sync or a backup wrote it again).</summary>
    internal Func<long, bool>? IsWrittenAgainAsItWas;

    /// <summary>The file is the version opened under another write time.</summary>
    internal void FollowWriteTime(long lastWriteTicksUtc) => _lastWriteTicksAtOpen = lastWriteTicksUtc;

    /// <summary>Closes the OS handle; the next read reopens the file. Safe to call at any time.</summary>
    public void Release()
    {
        if (_holds > 0) return;
        _file?.Dispose();
        _file = null;
    }

    private int _holds;

    /// <summary>Keeps the handle across several calls of ONE request (an interleave window reads many small ranges); <see cref="EndHold"/> releases it. Never across requests.</summary>
    internal void BeginHold() => _holds++;

    internal void EndHold()
    {
        if (_holds > 0 && --_holds == 0) Release();
    }

    private FileStream File
    {
        get
        {
            _file ??= OpenShared(Path);
            return _file;
        }
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        FileStream file = File;
        if (file.Position != _position) file.Position = _position;
        int read = file.Read(buffer, offset, count);
        _position += read;
        Interlocked.Add(ref _processBytesRead, read);
        return read;
    }

    public override long Seek(long offset, SeekOrigin origin)
    {
        _position = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _position + offset,
            _ => _length + offset,
        };
        return _position;
    }

    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => false;
    public override long Length => _length;
    public override long Position { get => _position; set => _position = value; }
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing)
    {
        if (disposing) Release();
        base.Dispose(disposing);
    }
}
