namespace RipDisc.Core;

/// <summary>
/// Tells when MakeMKV has stopped getting anywhere: no bytes saved and no change in its
/// percentages. Its other messages do not count, because it prints read errors over and over
/// while it is stuck. C# counterpart of Get-RipStallState in rip-disc.ps1.
/// </summary>
public class StallWatch
{
    private readonly TimeSpan _limit;
    private readonly object _lock = new();
    private DateTime _lastChange;
    private long _bytes;
    private string _progress = "";
    private bool _stalled;

    public StallWatch(TimeSpan limit, DateTime now)
    {
        _limit = limit;
        _lastChange = now;
    }

    /// <summary>A line MakeMKV printed.</summary>
    public void Line(string line, DateTime now)
    {
        if (ToolProgress.Parse(line) == null)
            return;
        lock (_lock)
        {
            if (line == _progress)
                return;
            _progress = line;
            _lastChange = now;
        }
    }

    /// <summary>
    /// Call every few seconds with the bytes saved so far. <c>Idle</c> is how long nothing has
    /// happened once that is past the limit, else null; <c>Changed</c> is true when it has just
    /// stalled or just started again.
    /// </summary>
    public (TimeSpan? Idle, bool Changed) Check(long bytes, DateTime now)
    {
        lock (_lock)
        {
            if (bytes != _bytes)
            {
                _bytes = bytes;
                _lastChange = now;
            }
            var idle = now - _lastChange;
            var stalled = idle >= _limit;
            var changed = stalled != _stalled;
            _stalled = stalled;
            return (stalled ? idle : null, changed);
        }
    }

    /// <summary>Bytes in a folder's MKV files. Windows' own listing lags behind for a file still being written, so each is opened.</summary>
    public static long SavedBytes(string folder)
    {
        long total = 0;
        try
        {
            foreach (var file in Directory.EnumerateFiles(folder, "*.mkv"))
            {
                try
                {
                    using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                    total += stream.Length;
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    try { total += new FileInfo(file).Length; } catch (IOException) { }
                }
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        return total;
    }
}
