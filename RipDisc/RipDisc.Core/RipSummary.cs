using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>What a run made, for the box shown when it ends.</summary>
public sealed record RipSummary
{
    /// <summary>Rips finished: one, or every job of a queue run.</summary>
    public int Rips { get; init; }
    /// <summary>The files this run made, not others that were in the folder.</summary>
    public int Files { get; init; }
    public long Bytes { get; init; }
    /// <summary>What the files are called when counted.</summary>
    public string Unit { get; init; } = "file";
    /// <summary>Only ripped: the encode waits in the queue.</summary>
    public bool Queued { get; init; }
    /// <summary>What needs a look although the run finished, or null.</summary>
    public string? Warning { get; init; }
    /// <summary>Why the run failed, or null.</summary>
    public string? Problem { get; init; }

    public RipSummary Plus(RipSummary next) => new()
    {
        Rips = Rips + next.Rips,
        Files = Files + next.Files,
        Bytes = Bytes + next.Bytes,
        Queued = Queued || next.Queued,
        Warning = Warning == null ? next.Warning : next.Warning == null ? Warning : $"{Warning} {next.Warning}",
        Problem = next.Problem ?? Problem
    };

    /// <summary>"Heat is finished"</summary>
    public string Heading(string name, bool failed) =>
        failed ? $"{name} did not finish" : Queued ? $"{name} is ripped" : $"{name} is finished";

    /// <summary>"6 files, 8.4 GB, took 1h 12m"</summary>
    public string Details(TimeSpan took)
    {
        var parts = new List<string>();
        if (Queued)
            parts.Add("Waiting in the queue to be encoded");
        if (Rips > 1)
            parts.Add($"{Rips} rips");
        if (Files > 0)
            parts.Add($"{Files} {Unit}{(Files == 1 ? "" : "s")}");
        if (Bytes > 0)
            parts.Add(Size(Bytes));
        parts.Add($"took {ToolProgress.FormatDuration(took)}");
        var line = string.Join(", ", parts);
        return char.ToUpper(line[0], CultureInfo.CurrentCulture) + line[1..];
    }

    // GB as Windows counts them, like the sizes in the log
    private static string Size(long bytes)
    {
        const double mb = 1024 * 1024;
        return bytes >= 1024 * mb ? $"{bytes / mb / 1024:0.0} GB" : $"{Math.Max(1, bytes / mb):0} MB";
    }
}

/// <summary>Collects what ripaudio prints at the end of a music CD.</summary>
public sealed class MusicOutcome
{
    private readonly List<string> _warnings = new();
    private int _files;
    private long _bytes;

    public string? Folder { get; private set; }

    /// <summary>Why ripaudio stopped without ripping, in its own words, or null.</summary>
    public string? Stopped { get; private set; }

    public void Read(string line)
    {
        var text = line.Trim();
        if (After(text, "Final location: ") is { } folder)
            Folder = folder;
        else if (After(text, "STOPPED (no questions mode): ") is { } why)
            Stopped = why;
        else if (Regex.Match(text, @"^Total size: ([\d.,]+) MB$") is { Success: true } size
            && double.TryParse(size.Groups[1].Value.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var mb))
            _bytes = (long)(mb * 1024 * 1024);
        else if (Regex.Match(text, @"^Total tracks: (\d+)$") is { Success: true } files)
            _files = int.Parse(files.Groups[1].Value, CultureInfo.InvariantCulture);
        else if (Regex.Match(text, @"^Skipped \(unreadable\): (\d+) ") is { Success: true } skipped)
            Warn(skipped, "could not be read");
        else if (Regex.Match(text, @"^Data errors: (\d+) ") is { Success: true } errors)
            Warn(errors, "had read errors");
        else if (Regex.Match(text, @"^Missing: (\d+) of \d+ ") is { Success: true } missing)
            Warn(missing, "not ripped");
        else if (Regex.Match(text, @"^Corrupt/zero-byte \(not usable\): (\d+) ") is { Success: true } corrupt)
            Warn(corrupt, "not usable");
    }

    public RipSummary Summary => new()
    {
        Rips = 1, Files = _files, Unit = "track", Bytes = _bytes, Warning = _warnings.Count > 0 ? string.Join(" ", _warnings) : null
    };

    private void Warn(Match match, string what) =>
        _warnings.Add($"{match.Groups[1].Value} {(match.Groups[1].Value == "1" ? "track" : "tracks")} {what}.");

    private static string? After(string text, string start) => text.StartsWith(start, StringComparison.Ordinal) ? text[start.Length..].Trim() : null;
}
