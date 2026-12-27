using System.Text;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

public enum LogResult { Finished, Failed, NotFinished }

/// <summary>One rip's log file: what it was, when it started and how it ended.</summary>
public sealed record RipLog(string Path, DateTime When, string What, LogResult Result);

/// <summary>The log files of recent rips, from this app, the scripts and ripaudio.</summary>
public static class RipLogs
{
    /// <summary>Where ripaudio keeps its logs.</summary>
    public const string MusicFolder = @"C:\Music\logs";

    private static readonly Regex Name = new(@"^(.+?)_(\d{8}_\d{6})$", RegexOptions.Compiled);
    private static readonly Regex Marker = new(@"={5,} *([A-Z][A-Z ]+?) *={5,}", RegexOptions.Compiled);

    /// <summary>The newest logs, newest first. A folder that is not there has none.</summary>
    public static IReadOnlyList<RipLog> Recent(IEnumerable<string> folders, int most = 200) =>
        folders.Distinct(StringComparer.OrdinalIgnoreCase).SelectMany(Files)
            .OrderByDescending(f => f.When).Take(most).Select(f => Describe(f.Path, f.When)).ToList();

    private static IEnumerable<(string Path, DateTime When)> Files(string folder)
    {
        try
        {
            return new DirectoryInfo(folder).GetFiles("*.log").Select(f => (f.FullName, Started(f))).ToList();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return Array.Empty<(string, DateTime)>(); }
    }

    private static DateTime Started(FileInfo file) =>
        Name.Match(System.IO.Path.GetFileNameWithoutExtension(file.Name)) is { Success: true } m &&
        DateTime.TryParseExact(m.Groups[2].Value, "yyyyMMdd_HHmmss", null, System.Globalization.DateTimeStyles.None, out var when)
            ? when : file.LastWriteTime;

    private static RipLog Describe(string path, DateTime when)
    {
        var file = System.IO.Path.GetFileNameWithoutExtension(path);
        var plain = Name.Match(file) is { Success: true } m ? m.Groups[1].Value : file;
        try
        {
            using var stream = Open(path);
            var head = Read(stream, 0, 3000);
            var end = Read(stream, Math.Max(0, stream.Length - 4000), 4000);
            string Field(string name) => Regex.Match(head, $@"^\[[^\]]*\] {name}: *(.+?)\s*$", RegexOptions.Multiline).Groups[1].Value;
            var what = Field("Album") is { Length: > 0 } album ? (Field("Artist") is { Length: > 0 } artist ? $"{artist} - {album}" : album)
                : Field("Title") is { Length: > 0 } title ? title + (Field("Season") is { Length: > 0 } s ? $" S{s}" : "") + (Field("Disc") is { Length: > 0 } d ? $" D{d}" : "")
                : plain;
            var last = Marker.Matches(end).LastOrDefault()?.Groups[1].Value ?? "";
            return new RipLog(path, when, what, last.EndsWith("COMPLETE", StringComparison.Ordinal) ? LogResult.Finished : last == "ERROR" ? LogResult.Failed : LogResult.NotFinished);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return new RipLog(path, when, plain, LogResult.NotFinished); }
    }

    /// <summary>The log's text; only the last part of a very long one. A rip may still be writing it.</summary>
    public static string ReadText(string path, int most = 1_000_000)
    {
        try
        {
            using var stream = Open(path);
            var from = Math.Max(0, stream.Length - most);
            return (from > 0 ? $"(only the last part of this long log is shown){Environment.NewLine}" : "") + Read(stream, from, most);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return $"The log could not be read: {ex.Message}"; }
    }

    private static FileStream Open(string path) => new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    private static string Read(FileStream stream, long from, int most)
    {
        stream.Position = from;
        var bytes = new byte[(int)Math.Min(most, stream.Length - from)];
        return Encoding.UTF8.GetString(bytes, 0, stream.ReadAtLeast(bytes, bytes.Length, throwOnEndOfStream: false)).TrimStart('\uFEFF');
    }
}
