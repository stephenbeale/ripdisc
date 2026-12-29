using RipDisc.Core;

namespace RipDisc.WinForms;

/// <param name="UnknownMakeMkvRips">MakeMKV rips whose drive could not be told: then no drive is safe to read.</param>
internal sealed record DrivesBusy(IReadOnlyList<string> Drives, int UnknownMakeMkvRips)
{
    /// <summary>
    /// Drives another rip is using, found without touching any drive (see <see cref="BusyDrives"/>):
    /// ripaudio's claims, each cyanrip's "-d X:", and each MakeMKV rip's drive from its log.
    /// Gives up on the process list after a few seconds and returns what it has: the claims
    /// alone when Windows is slow to list processes.
    /// </summary>
    /// <param name="mine">The tab that asks: its own drive does not count.</param>
    public static async Task<DrivesBusy> FindAsync(RunClaims claims, object mine, string logDirectory)
    {
        var claimed = await Task.Run(() => BusyDrives.ClaimedDrives(BusyDrives.DefaultClaimDirectory, BusyDrives.ProcessStartTime));
        var fromProcesses = Task.Run(() =>
        {
            try
            {
                using var searcher = new System.Management.ManagementObjectSearcher(
                    "SELECT Name, CommandLine FROM Win32_Process WHERE Name = 'cyanrip.exe' OR Name LIKE 'makemkvcon%'");
                using var results = searcher.Get();
                var processes = results.Cast<System.Management.ManagementObject>()
                    .Select(o => (Name: (o["Name"] as string) ?? "", CommandLine: o["CommandLine"] as string))
                    .ToList();
                var cyanrip = BusyDrives.CyanripDrives(processes
                    .Where(p => p.Name.Equals("cyanrip.exe", StringComparison.OrdinalIgnoreCase)).Select(p => p.CommandLine));
                var makeMkv = BusyDrives.MakeMkvBusyDrives(processes
                    .Where(p => p.Name.StartsWith("makemkvcon", StringComparison.OrdinalIgnoreCase)).Select(p => p.CommandLine),
                    logDirectory, TimeSpan.FromDays(3), DateTime.Now);
                return new DrivesBusy(cyanrip.Concat(makeMkv.Drives).ToList(), makeMkv.UnknownRips);
            }
            catch (Exception ex) when (ex is System.Management.ManagementException or System.Runtime.InteropServices.COMException or UnauthorizedAccessException)
            {
                return new DrivesBusy(Array.Empty<string>(), RunningMakeMkvCount());
            }
        });
        var finished = await Task.WhenAny(fromProcesses, Task.Delay(TimeSpan.FromSeconds(4)));
        // Windows too slow to say which drives: a running MakeMKV still means no drive is safe to read
        var found = finished == fromProcesses ? fromProcesses.Result : new DrivesBusy(Array.Empty<string>(), RunningMakeMkvCount());
        // Drives other tabs of this window are ripping count as busy too
        var otherTabs = claims.DrivesInUse(except: mine);
        return new DrivesBusy(claimed.Concat(found.Drives).Concat(otherTabs).Distinct(StringComparer.OrdinalIgnoreCase).ToList(), found.UnknownMakeMkvRips);
    }

    private static int RunningMakeMkvCount()
    {
        var running = System.Diagnostics.Process.GetProcesses();
        try { return running.Count(p => p.ProcessName.StartsWith("makemkvcon", StringComparison.OrdinalIgnoreCase)); }
        finally { foreach (var p in running) p.Dispose(); }
    }
}
