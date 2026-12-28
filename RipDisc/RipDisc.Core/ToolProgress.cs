using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

public enum ProgressTool { MakeMkv, HandBrake }

/// <summary>
/// One progress report from MakeMKV or HandBrake. <see cref="Percent"/> is 0-100 for the
/// whole MakeMKV save or the current HandBrake encode; <see cref="Eta"/> is HandBrake's own
/// estimate (MakeMKV gives none).
/// </summary>
public record ToolProgressUpdate(ProgressTool Tool, double Percent, TimeSpan? Eta)
{
    /// <summary>MakeMKV is still reading the disc's contents; its percentage is not the rip's.</summary>
    public bool Scanning { get; init; }
}

/// <summary>
/// Follows one run's output. MakeMKV prints the same progress lines while it scans the disc,
/// up to 100%, and starts again from 0 when it saves; only the saving is the rip.
/// </summary>
public class ToolProgressReader
{
    private static readonly Regex SavingStarted = new(@"^\s*(Saving \d+ titles|Current operation: Saving)", RegexOptions.Compiled);
    private bool _saving;

    /// <summary>MakeMKV has read the disc and starts to copy.</summary>
    public static bool IsCopyingStart(string line) => SavingStarted.IsMatch(line);

    /// <summary>The progress in the line, or null for any other output.</summary>
    public ToolProgressUpdate? Read(string line)
    {
        if (SavingStarted.IsMatch(line))
            _saving = true;
        var progress = ToolProgress.Parse(line);
        return progress is { Tool: ProgressTool.MakeMkv } && !_saving ? progress with { Percent = 0, Scanning = true } : progress;
    }
}

/// <summary>Recognises the progress lines MakeMKV and HandBrakeCLI print, so a front end can show a bar instead.</summary>
public static class ToolProgress
{
    // makemkvcon --progress=-same: "Current progress - 42%  , Total progress - 17% "
    // (same pattern as ConvertFrom-MakeMkvProgressLine in rip-disc.ps1)
    private static readonly Regex MakeMkv = new(@"Current progress\s*-\s*(\d+)%\s*,\s*Total progress\s*-\s*(\d+)%", RegexOptions.Compiled);

    // HandBrakeCLI: "Encoding: task 1 of 1, 45.67 % (120.50 fps, avg 110.20 fps, ETA 00h05m12s)"
    // (the part in brackets is missing for the first few seconds)
    private static readonly Regex HandBrake = new(@"Encoding: task \d+ of \d+, (\d+(?:\.\d+)?) %(?:.*?ETA (\d+)h(\d+)m(\d+)s)?", RegexOptions.Compiled);

    /// <summary>The progress in the line, or null for any other output.</summary>
    public static ToolProgressUpdate? Parse(string? line)
    {
        if (string.IsNullOrEmpty(line))
            return null;

        var m = MakeMkv.Match(line);
        if (m.Success)
            return new ToolProgressUpdate(ProgressTool.MakeMkv, Clamp(int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture)), null);

        m = HandBrake.Match(line);
        if (m.Success)
        {
            TimeSpan? eta = m.Groups[2].Success
                ? new TimeSpan(int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture),
                               int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture),
                               int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture))
                : null;
            return new ToolProgressUpdate(ProgressTool.HandBrake, Clamp(double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)), eta);
        }
        return null;
    }

    /// <summary>"<1m", "12m", "1h 05m": short and without seconds, like rip-disc.ps1's Format-RipDuration.</summary>
    public static string FormatDuration(TimeSpan span)
    {
        if (span.TotalHours >= 1)
            return $"{(int)Math.Floor(span.TotalHours)}h {span.Minutes:00}m";
        if (span.TotalMinutes >= 1)
            return $"{(int)Math.Floor(span.TotalMinutes)}m";
        return "<1m";
    }

    /// <summary>
    /// Time left from the time taken so far, or null until there is enough to go on
    /// (at least 1% done and 20 seconds in) - early estimates jump about too much.
    /// </summary>
    public static TimeSpan? EstimateRemaining(TimeSpan elapsed, double percent)
    {
        if (percent < 1 || percent >= 100 || elapsed < TimeSpan.FromSeconds(20))
            return null;
        return TimeSpan.FromSeconds(elapsed.TotalSeconds * (100 - percent) / percent);
    }

    private static double Clamp(double percent) => Math.Max(0, Math.Min(100, percent));
}
