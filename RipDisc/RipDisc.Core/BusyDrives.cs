using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>
/// Drives another rip is using, found without touching any drive: ripaudio's drive claims
/// (%LOCALAPPDATA%\RipTools\drive-claims\&lt;letter&gt;.claim, written by rip-audio.ps1) and the
/// "-d X:" of each running cyanrip. C# counterpart of Get-RipDriveClaimLetters and
/// Get-CyanripBusyDrives in rip-disc.ps1.
/// </summary>
public static class BusyDrives
{
    public static string DefaultClaimDirectory =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "RipTools", "drive-claims");

    private static readonly Regex CyanripDrive = new(@"(?:^|\s)-d\s+""?([A-Za-z]):?", RegexOptions.Compiled);

    /// <summary>
    /// Letters ("D:") of live claims: the claiming process is still running and started at the
    /// time the claim records (so a reused process id does not count). A claim file whose owner
    /// is gone is a leftover and ignored. <paramref name="processStart"/> gives a process's start
    /// time, or null when it is not running.
    /// </summary>
    public static IReadOnlyList<string> ClaimedDrives(string claimDirectory, Func<int, DateTimeOffset?> processStart)
    {
        var letters = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        string[] files;
        try
        {
            if (!Directory.Exists(claimDirectory))
                return Array.Empty<string>();
            files = Directory.GetFiles(claimDirectory, "*.claim");
        }
        catch (IOException) { return Array.Empty<string>(); }
        catch (UnauthorizedAccessException) { return Array.Empty<string>(); }

        foreach (var file in files)
        {
            var name = Path.GetFileNameWithoutExtension(file);
            if (!Regex.IsMatch(name, "^[A-Za-z]$"))
                continue;

            var fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (var line in File.ReadAllLines(file))
                {
                    var m = Regex.Match(line, @"^(\w+)=(.*)$");
                    if (m.Success)
                        fields[m.Groups[1].Value] = m.Groups[2].Value.Trim();
                }
            }
            catch (IOException) { continue; }
            catch (UnauthorizedAccessException) { continue; }

            if (!fields.TryGetValue("Pid", out var pidText) || !int.TryParse(pidText, out var pid))
                continue;
            if (!fields.TryGetValue("ProcessStart", out var startText) ||
                !DateTimeOffset.TryParse(startText, CultureInfo.InvariantCulture, DateTimeStyles.None, out var claimedStart))
                continue;

            var actual = processStart(pid);
            // Claims store the start time with 100 ns precision; allow a little slack
            if (actual != null && Math.Abs((actual.Value - claimedStart).TotalSeconds) < 1)
                letters.Add(name.ToUpperInvariant() + ":");
        }
        return letters.ToList();
    }

    /// <summary>Letters ("G:") from cyanrip command lines' "-d X:" (case-sensitive: "-D" is its output folder).</summary>
    public static IReadOnlyList<string> CyanripDrives(IEnumerable<string?> commandLines)
    {
        var letters = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var line in commandLines)
        {
            if (line == null)
                continue;
            var m = CyanripDrive.Match(line);
            if (m.Success)
                letters.Add(m.Groups[1].Value.ToUpperInvariant() + ":");
        }
        return letters.ToList();
    }

    private static readonly Regex MakeMkvRipCommand =
        new(@"\smkv\s+disc:(\d+)\s+\S+\s+""?([^""]+?)""?(\s+--|\s*$)", RegexOptions.Compiled);
    private static readonly Regex LogDriveLine = new(@"\] Drive: ([A-Za-z]):?\s*$", RegexOptions.Compiled);

    /// <summary>
    /// Running MakeMKV rips from makemkvcon command lines ("mkv disc:1 all "C:\Video\X\Disc1" ..."):
    /// MakeMKV's drive number and output folder. Info queries and other commands are not rips.
    /// C# counterpart of Get-MakeMkvRips in rip-disc.ps1.
    /// </summary>
    public static IReadOnlyList<MakeMkvRip> MakeMkvRips(IEnumerable<string?> commandLines)
    {
        var rips = new List<MakeMkvRip>();
        foreach (var line in commandLines)
        {
            if (line == null)
                continue;
            var m = MakeMkvRipCommand.Match(line);
            if (m.Success)
                rips.Add(new MakeMkvRip(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), m.Groups[2].Value.TrimEnd('\\')));
        }
        return rips;
    }

    /// <summary>
    /// The drive letter ("D:") a MakeMKV rip is reading, from the log of the rip that started it:
    /// the log whose MakeMKV command names the same disc:N and folder, and its "Drive: D:" line.
    /// Both rip-disc.ps1 and RipDisc log these. Runs started with a drive index only (no letter)
    /// log "Drive Index:" instead and give null, as does no matching log. No drive is touched.
    /// <paramref name="logFiles"/> should be newest first: the newest matching log wins.
    /// </summary>
    public static string? MakeMkvRipDrive(MakeMkvRip rip, IEnumerable<string> logFiles)
    {
        var needle = $"disc:{rip.Index} all \"{rip.OutputFolder}\"";
        foreach (var file in logFiles)
        {
            string[] lines;
            try { lines = File.ReadAllLines(file); }
            catch (IOException) { continue; }
            catch (UnauthorizedAccessException) { continue; }

            if (!lines.Any(l => l.Contains(needle, StringComparison.OrdinalIgnoreCase)))
                continue;
            foreach (var line in lines)
            {
                var m = LogDriveLine.Match(line);
                if (m.Success)
                    return m.Groups[1].Value.ToUpperInvariant() + ":";
            }
            return null;
        }
        return null;
    }

    /// <summary>
    /// Drives running MakeMKV rips are reading (found from their logs), and how many rips
    /// could not be tied to a drive. Logs older than <paramref name="maxLogAge"/> are skipped.
    /// </summary>
    public static MakeMkvBusy MakeMkvBusyDrives(IEnumerable<string?> commandLines, string logDirectory, TimeSpan maxLogAge, DateTime now)
    {
        var lines = commandLines.ToList();
        var letters = new SortedSet<string>(MakeMkvLetterDrives(lines), StringComparer.OrdinalIgnoreCase);
        var rips = MakeMkvRips(lines);
        if (rips.Count == 0)
            return new MakeMkvBusy(letters.ToList(), 0);

        IReadOnlyList<string> logs;
        try
        {
            logs = Directory.Exists(logDirectory)
                ? new DirectoryInfo(logDirectory).GetFiles("*.log")
                    .Where(f => now - f.LastWriteTime < maxLogAge)
                    .OrderByDescending(f => f.LastWriteTime)
                    .Select(f => f.FullName)
                    .ToList()
                : Array.Empty<string>();
        }
        catch (IOException) { logs = Array.Empty<string>(); }
        catch (UnauthorizedAccessException) { logs = Array.Empty<string>(); }

        var unknown = 0;
        foreach (var rip in rips)
        {
            var letter = MakeMkvRipDrive(rip, logs);
            if (letter != null)
                letters.Add(letter);
            else
                unknown++;
        }
        return new MakeMkvBusy(letters.ToList(), unknown);
    }

    // RipDisc itself (this app and RipDisc.exe) names the drive in the command: mkv dev:D: all "folder"
    private static readonly System.Text.RegularExpressions.Regex MakeMkvLetterCommand =
        new(@"\bmkv\s+dev:([A-Za-z]):", System.Text.RegularExpressions.RegexOptions.Compiled | System.Text.RegularExpressions.RegexOptions.IgnoreCase);

    /// <summary>Drives named outright in running MakeMKV rip commands ("mkv dev:D: all ...").</summary>
    public static IReadOnlyList<string> MakeMkvLetterDrives(IEnumerable<string?> commandLines) =>
        commandLines.Where(l => l != null).Select(l => MakeMkvLetterCommand.Match(l!)).Where(m => m.Success)
            .Select(m => m.Groups[1].Value.ToUpperInvariant() + ":").Distinct().ToList();

    /// <summary>A running process's start time, or null.</summary>
    public static DateTimeOffset? ProcessStartTime(int pid)
    {
        try
        {
            using var p = System.Diagnostics.Process.GetProcessById(pid);
            return new DateTimeOffset(p.StartTime);
        }
        catch (ArgumentException) { return null; }
        catch (InvalidOperationException) { return null; }
        catch (System.ComponentModel.Win32Exception) { return null; }
    }
}

/// <summary>A running MakeMKV rip: MakeMKV's drive number (disc:N) and the folder it saves to.</summary>
public sealed record MakeMkvRip(int Index, string OutputFolder);

/// <summary>Drives MakeMKV rips are reading, and how many running rips could not be tied to a drive.</summary>
public sealed record MakeMkvBusy(IReadOnlyList<string> Drives, int UnknownRips);
