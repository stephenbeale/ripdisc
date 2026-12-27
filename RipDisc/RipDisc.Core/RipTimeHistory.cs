using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>
/// How long encoding takes compared with ripping, from past rip logs, so the window can say
/// when the whole rip (not just MakeMKV) should be done. On this PC (2026-12-22, 191 logs) a DVD's
/// encode took about 0.9x its rip time and a Blu-ray's about 6x.
/// </summary>
public static class RipTimeHistory
{
    public const double DefaultDvdRatio = 0.9;
    public const double DefaultBlurayRatio = 5.0;

    private static readonly Regex Stamp = new(@"^\[(\d{4}-\d\d-\d\d \d\d:\d\d:\d\d)\]");

    /// <summary>
    /// How far the whole job is, 0-100: ripping gets the share of the time it usually takes
    /// beside encoding, so the figure goes on rising when the encode starts.
    /// </summary>
    public static double OverallPercent(bool encoding, double stagePercent, double encodeToRipRatio)
    {
        var rip = 1 / (1 + Math.Max(0, encodeToRipRatio));
        var stage = Math.Clamp(stagePercent, 0, 100);
        return encoding ? rip * 100 + (1 - rip) * stage : rip * stage;
    }

    /// <summary>Median encode/rip time ratio of the newest matching logs, or the default.</summary>
    public static double EncodeToRipRatio(string logDirectory, bool bluray, int newest = 40, EncodeQuality? quality = null)
    {
        quality ??= EncodeQuality.Standard;
        var usual = Default(bluray) * quality.TimeFactor;
        try
        {
            if (!Directory.Exists(logDirectory))
                return usual;
            var ratios = new DirectoryInfo(logDirectory).GetFiles("*.log")
                .OrderByDescending(f => f.LastWriteTimeUtc)
                .Select(f => TryRead(f.FullName))
                .Where(r => r != null && r.Value.Bluray == bluray && r.Value.Preset == quality.Preset)
                .Take(newest)
                .Select(r => r!.Value.Ratio)
                .OrderBy(r => r)
                .ToList();
            return ratios.Count >= 3 ? ratios[ratios.Count / 2] : usual;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return usual;
        }
    }

    /// <summary>Reads one log: (encode time / rip time, Blu-ray?, HandBrake's preset), or null when it has no full rip and encode.</summary>
    public static (double Ratio, bool Bluray, string Preset)? TryRead(string path)
    {
        try { return Parse(File.ReadLines(path)); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return null; }
    }

    public static (double Ratio, bool Bluray, string Preset)? Parse(IEnumerable<string> lines)
    {
        DateTime? ripStart = null, ripEnd = null, encStart = null, encEnd = null;
        var bluray = false;
        var preset = EncodeQuality.Standard.Preset; // logs from before there was a choice do not say
        foreach (var line in lines)
        {
            if (!bluray && (line.Contains("Feature-BluRay") || line.Contains(@"\Bluray\") ||
                            Regex.IsMatch(line, @"Type:\s*Blu-?ray", RegexOptions.IgnoreCase) || line.Contains("Switched to Blu-ray")))
                bluray = true;
            var m = Stamp.Match(line);
            if (!m.Success)
                continue;
            var at = DateTime.ParseExact(m.Groups[1].Value, "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            if (Regex.Match(line, @"HandBrake preset: (.+?)\s*$") is { Success: true } used) preset = used.Groups[1].Value;
            if (line.Contains("STEP 1/4: Starting MakeMKV")) ripStart = at;
            else if (line.Contains("MakeMKV rip complete")) ripEnd = at;
            else if (line.Contains("STEP 2/4: Starting HandBrake")) encStart = at;
            else if (line.Contains("HandBrake encoding complete")) encEnd = at;
        }
        if (ripStart == null || ripEnd == null || encStart == null || encEnd == null)
            return null;
        var rip = (ripEnd.Value - ripStart.Value).TotalSeconds;
        var enc = (encEnd.Value - encStart.Value).TotalSeconds;
        // Very short rips (a single trailer, a test) say little about a whole disc
        if (rip < 300 || enc <= 0)
            return null;
        return (enc / rip, bluray, preset);
    }

    /// <summary>"09:41", or "tomorrow 00:15" past midnight.</summary>
    public static string ClockTime(DateTime now, TimeSpan fromNow)
    {
        var at = now + fromNow;
        return (at.Date > now.Date ? "tomorrow " : "") + at.ToString("HH:mm", CultureInfo.InvariantCulture);
    }

    private static double Default(bool bluray) => bluray ? DefaultBlurayRatio : DefaultDvdRatio;
}
