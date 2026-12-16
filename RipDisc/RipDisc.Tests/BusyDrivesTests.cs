using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public sealed class BusyDrivesTests : IDisposable
{
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "ripdisc-claims-" + Guid.NewGuid().ToString("N"));
    private static readonly DateTimeOffset Start = DateTimeOffset.Parse("2026-12-16T19:04:36.5009011+00:00");

    public BusyDrivesTests() => Directory.CreateDirectory(_dir);

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); } catch (IOException) { }
    }

    // The format rip-audio.ps1 writes (seen live 2026-12-16)
    private void Claim(string letter, int pid, string start = "2026-12-16T19:04:36.5009011+00:00") =>
        File.WriteAllText(Path.Combine(_dir, letter + ".claim"),
            $"Pid={pid}\r\nProcessStart={start}\r\nClaimed=21:05\r\nTool=ripaudio\r\nAlbum=John Lennon - Working Class Hero: The Definitive Lennon Disc 2\r\n");

    [Fact]
    public void Live_claim_marks_its_drive_busy()
    {
        Claim("D", 5180);
        Assert.Equal(new[] { "D:" }, BusyDrives.ClaimedDrives(_dir, pid => pid == 5180 ? Start : null));
    }

    [Fact]
    public void Claim_whose_process_has_gone_is_a_leftover()
    {
        Claim("D", 5180);
        Assert.Empty(BusyDrives.ClaimedDrives(_dir, _ => null));
    }

    [Fact]
    public void Reused_process_id_with_another_start_time_does_not_count()
    {
        Claim("D", 5180);
        Assert.Empty(BusyDrives.ClaimedDrives(_dir, _ => Start.AddMinutes(5)));
    }

    [Fact]
    public void Start_time_shown_in_another_offset_still_matches()
    {
        Claim("g", 42);
        Assert.Equal(new[] { "G:" }, BusyDrives.ClaimedDrives(_dir, _ => Start.ToOffset(TimeSpan.FromHours(1))));
    }

    [Fact]
    public void Bad_claim_files_and_a_missing_folder_are_ignored()
    {
        File.WriteAllText(Path.Combine(_dir, "D.claim"), "Pid=abc\r\n");
        File.WriteAllText(Path.Combine(_dir, "notadrive.claim"), "Pid=1\r\nProcessStart=2026-12-16T19:04:36+00:00\r\n");
        File.WriteAllText(Path.Combine(_dir, "E.claim"), "Pid=1\r\n");
        Assert.Empty(BusyDrives.ClaimedDrives(_dir, _ => Start));
        Assert.Empty(BusyDrives.ClaimedDrives(Path.Combine(_dir, "missing"), _ => Start));
    }

    [Fact]
    public void Cyanrip_drive_comes_from_lower_case_d_only()
    {
        var lines = new[]
        {
            "\"C:\\x\\cyanrip.exe\" -D \"Working Class Hero The Definitive Lennon Disc 2\" -o flac -d D: -s 0 -R 1",
            "\"C:\\x\\cyanrip.exe\" -I -N -d G: -s 0",
            "\"C:\\x\\cyanrip.exe\" -D \"E Street\" -o flac",
            null
        };
        Assert.Equal(new[] { "D:", "G:" }, BusyDrives.CyanripDrives(lines));
    }
}
