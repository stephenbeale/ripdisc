using RipDisc.Core;

namespace RipDisc.Tests;

public class RipSummaryTests
{
    private const long GB = 1024L * 1024 * 1024;

    [Fact]
    public void Details_SayWhatWasMadeAndHowLongItTook()
    {
        var took = TimeSpan.FromMinutes(72);
        Assert.Equal("6 files, 8.5 GB, took 1h 12m", new RipSummary { Rips = 1, Files = 6, Bytes = 17 * GB / 2 }.Details(took));
        Assert.Equal("1 file, 300 MB, took 5m", new RipSummary { Rips = 1, Files = 1, Bytes = 300L * 1024 * 1024 }.Details(TimeSpan.FromMinutes(5)));
        Assert.Equal("Waiting in the queue to be encoded, took 1h 12m", new RipSummary { Rips = 1, Queued = true }.Details(took));
        Assert.Equal("Took 1h 12m", new RipSummary { Problem = "x" }.Details(took));
    }

    [Fact]
    public void Heading_TellsFinishedRippedAndFailedApart()
    {
        Assert.Equal("Heat is finished", new RipSummary { Rips = 1 }.Heading("Heat", failed: false));
        Assert.Equal("Heat is ripped", new RipSummary { Rips = 1, Queued = true }.Heading("Heat", failed: false));
        Assert.Equal("Heat did not finish", new RipSummary { Problem = "x" }.Heading("Heat", failed: true));
    }

    [Fact]
    public void Plus_AddsUpAQueueRun()
    {
        var both = new RipSummary { Rips = 1, Files = 2, Bytes = GB, Warning = "A." }.Plus(new RipSummary { Rips = 1, Files = 3, Bytes = GB, Warning = "B." });
        Assert.Equal("2 rips, 5 files, 2.0 GB, took <1m", both.Details(TimeSpan.Zero));
        Assert.Equal("A. B.", both.Warning);
    }

    [Fact]
    public void MusicOutcome_ReadsTheEndOfRipAudio()
    {
        var cd = new MusicOutcome();
        foreach (var line in new[]
        {
            "Final Output: F:\\Music\\Somewhere else", "Final location: F:\\Music\\Dire Straits\\Brothers in Arms", "  Total tracks: 9", "  Total size: 412.4 MB",
            "  Skipped (unreadable): 1 track(s) (tracks 4)", "  Missing: 2 of 12 track(s) never ripped (tracks 11, 12) - re-run this command"
        })
            cd.Read(line);
        Assert.Equal("F:\\Music\\Dire Straits\\Brothers in Arms", cd.Folder);
        Assert.Equal("9 tracks, 412 MB, took 6m", cd.Summary.Details(TimeSpan.FromMinutes(6)));
        Assert.Equal("1 track could not be read. 2 tracks not ripped.", cd.Summary.Warning);
    }

    [Fact]
    public void MusicOutcome_MatchesThePackedScript()
    {
        var folder = AppContext.BaseDirectory;
        while (folder != null && !File.Exists(Path.Combine(folder, "ripaudio", "rip-audio.ps1")))
            folder = Path.GetDirectoryName(folder);
        if (folder == null)
            return; // run from a copy of the test folder
        var script = File.ReadAllText(Path.Combine(folder, "ripaudio", "rip-audio.ps1"));
        foreach (var words in new[] { "\"Final location: $", "\"  Total tracks: $", "\"  Total size: $", "\"  Skipped (unreadable): $", "\"  Data errors: $", "\"  Missing: $", "\"  Corrupt/zero-byte (not usable): $" })
            Assert.Contains(words, script);
    }

    [Fact]
    public void Taskbar_AveragesTheRipsWithAFigure()
    {
        Assert.Equal(new TaskbarState(false, null, false), TaskbarState.Of(Array.Empty<double?>(), false));
        Assert.Equal(new TaskbarState(true, null, false), TaskbarState.Of(new double?[] { null }, false));
        Assert.Equal(new TaskbarState(true, 50, false), TaskbarState.Of(new double?[] { 20, null, 80 }, false));
        Assert.Equal(new TaskbarState(false, null, true), TaskbarState.Of(Array.Empty<double?>(), true));
    }
}
