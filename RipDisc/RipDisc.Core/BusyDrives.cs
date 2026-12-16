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
