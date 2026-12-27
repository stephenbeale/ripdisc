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

    // Real command lines and log lines from 2026-12-20 (Meru on D:, Million Dollar Baby on G:)
    private const string MeruCommand = @"""C:\Program Files (x86)\MakeMKV\makemkvcon64.exe"" mkv disc:1 all ""C:\Video\Meru\Disc1"" --minlength=120 --progress=-same";
    private const string BabyCommand = @"""C:\Program Files (x86)\MakeMKV\makemkvcon64.exe"" mkv disc:0 all ""C:\Video\Million Dollar Baby\Disc1"" --minlength=120 --progress=-same";

    private string Log(string name, DateTime written, params string[] lines)
    {
        var path = Path.Combine(_dir, name);
        File.WriteAllLines(path, lines);
        File.SetLastWriteTime(path, written);
        return path;
    }

    [Fact]
    public void MakeMkv_rips_are_read_from_command_lines_and_info_queries_ignored()
    {
        var rips = BusyDrives.MakeMkvRips(new[]
        {
            MeruCommand,
            @"""C:\Program Files (x86)\MakeMKV\makemkvcon64.exe"" -r --cache=1 info disc:9999",
            @"makemkvcon mkv disc:2 all C:\Video\X\Disc1\",
            null
        });
        Assert.Equal(new[] { new MakeMkvRip(1, @"C:\Video\Meru\Disc1"), new MakeMkvRip(2, @"C:\Video\X\Disc1") }, rips);
    }

    [Fact]
    public void Rip_drive_comes_from_the_log_that_names_its_disc_and_folder()
    {
        var now = DateTime.Now;
        Log("Million Dollar Baby_disc1.log", now,
            "[2026-12-20 19:33:10] Drive: G:",
            "[2026-12-20 19:33:11] MakeMKV command: makemkvcon mkv disc:0 all \"C:\\Video\\Million Dollar Baby\\Disc1\" --minlength=120 --progress=-same");
        Log("Meru_disc1.log", now,
            "[2026-12-20 19:32:31] Drive: D:",
            "[2026-12-20 19:32:33] MakeMKV command: makemkvcon mkv disc:1 all \"C:\\Video\\Meru\\Disc1\" --minlength=120 --progress=-same");

        var busy = BusyDrives.MakeMkvBusyDrives(new[] { MeruCommand, BabyCommand }, _dir, TimeSpan.FromDays(3), now);
        Assert.Equal(new[] { "D:", "G:" }, busy.Drives);
        Assert.Equal(0, busy.UnknownRips);
    }

    [Fact]
    public void Newest_matching_log_wins_and_old_logs_are_skipped()
    {
        var now = DateTime.Now;
        // An earlier rip of the same disc from another drive, still recent
        Log("Meru_old.log", now.AddHours(-5), "[x] Drive: H:", "[x] MakeMKV command: makemkvcon mkv disc:1 all \"C:\\Video\\Meru\\Disc1\" --x");
        Log("Meru_new.log", now.AddMinutes(-1), "[x] Drive: D:", "[x] MakeMKV command: makemkvcon mkv disc:1 all \"C:\\Video\\Meru\\Disc1\" --x");
        Assert.Equal(new[] { "D:" }, BusyDrives.MakeMkvBusyDrives(new[] { MeruCommand }, _dir, TimeSpan.FromDays(3), now).Drives);

        File.SetLastWriteTime(Path.Combine(_dir, "Meru_new.log"), now.AddDays(-4));
        Assert.Equal(new[] { "H:" }, BusyDrives.MakeMkvBusyDrives(new[] { MeruCommand }, _dir, TimeSpan.FromDays(3), now).Drives);
    }

    [Fact]
    public void Rip_without_a_drive_letter_in_its_log_is_unknown()
    {
        var now = DateTime.Now;
        // Started with -DriveIndex: the log has "Drive Index:", not a letter
        Log("Meru.log", now, "[x] Drive Index: 1", "[x] MakeMKV command: makemkvcon mkv disc:1 all \"C:\\Video\\Meru\\Disc1\" --x");
        var busy = BusyDrives.MakeMkvBusyDrives(new[] { MeruCommand, BabyCommand }, _dir, TimeSpan.FromDays(3), now);
        Assert.Empty(busy.Drives);
        Assert.Equal(2, busy.UnknownRips);
    }

    [Fact]
    public void No_MakeMkv_rips_means_nothing_busy_even_without_a_log_folder()
    {
        var busy = BusyDrives.MakeMkvBusyDrives(Array.Empty<string>(), Path.Combine(_dir, "missing"), TimeSpan.FromDays(3), DateTime.Now);
        Assert.Empty(busy.Drives);
        Assert.Equal(0, busy.UnknownRips);
        var unknown = BusyDrives.MakeMkvBusyDrives(new[] { MeruCommand }, Path.Combine(_dir, "missing"), TimeSpan.FromDays(3), DateTime.Now);
        Assert.Equal(1, unknown.UnknownRips);
    }

    // Real command lines of two rips the app started (2026-12-21): another window read both drives
    [Fact]
    public void MakeMkvRipStartedByTheApp_NamesItsDrive()
    {
        var busy = BusyDrives.MakeMkvBusyDrives(new[]
        {
            "\"C:\\Program Files (x86)\\MakeMKV\\makemkvcon64.exe\" mkv dev:D: all \"C:\\Video\\New Years Eve\" --minlength=120 --progress=-same",
            "\"C:\\Program Files (x86)\\MakeMKV\\makemkvcon64.exe\" mkv dev:G: all \"C:\\Video\\Little Big Man\" --minlength=120 --progress=-same"
        }, @"C:\no such folder", TimeSpan.FromDays(3), DateTime.Now);

        Assert.Equal(new[] { "D:", "G:" }, busy.Drives);
        Assert.Equal(0, busy.UnknownRips);
    }
}
