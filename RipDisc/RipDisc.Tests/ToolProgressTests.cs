using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class ToolProgressTests
{
    [Fact]
    public void Reader_LeavesOutTheDiscScan()
    {
        var reader = new ToolProgressReader();
        const string done = "Current progress - 100%  , Total progress - 100% ";
        Assert.Equal((0, true), (reader.Read(done)!.Percent, reader.Read(done)!.Scanning));
        Assert.Null(reader.Read("Saving 5 titles into directory file://C:/Video/X"));
        var saving = reader.Read("Current progress - 9%  , Total progress - 2% ")!;
        Assert.Equal((2, false), (saving.Percent, saving.Scanning));
        // A queued encode has no MakeMKV before it
        Assert.False(new ToolProgressReader().Read("Encoding: task 1 of 1, 45.67 %")!.Scanning);
    }

    [Theory]
    [InlineData(@"F:\Series\X\Season 3\Disc2", true)]
    [InlineData(@"F:\Series\X\Season 3", true)]
    [InlineData(@"F:\Series\X\Season 3\Disc1", false)]
    [InlineData(@"F:\Series\X\Season 3\Disc", false)]
    public void Claims_KnowWhereARipIsSaving(string folder, bool saving)
    {
        var claims = new RunClaims();
        var tab = new object();
        claims.TryClaimRip(tab, "D:", "X", "tab 1", finalFolder: @"F:\Series\X\Season 3\Disc2");
        Assert.Equal(saving, claims.IsSavingInto(folder));
        Assert.Equal(saving ? new[] { @"F:\Series\X\Season 3\Disc2" } : Array.Empty<string>(), claims.SavingInto(folder));
        claims.Release(tab);
        Assert.False(claims.IsSavingInto(folder));
    }

    [Theory]
    [InlineData(false, 50, 1, 25)]   // ripping and encoding take as long as each other
    [InlineData(false, 100, 1, 50)]
    [InlineData(true, 0, 1, 50)]     // the encode carries on where the rip stopped
    [InlineData(true, 100, 1, 100)]
    [InlineData(false, 100, 3, 25)]  // encoding takes three times as long
    [InlineData(false, 40, 0, 40)]   // only ripping: the encode is queued
    public void OverallPercent_JoinsRippingAndEncoding(bool encoding, double stage, double ratio, double expected) =>
        Assert.Equal(expected, RipTimeHistory.OverallPercent(encoding, stage, ratio), 3);

    [Theory]
    [InlineData("Current progress - 42%  , Total progress - 17% ", 17)]
    [InlineData("Current progress - 100%  , Total progress - 100% ", 100)]
    [InlineData("Current progress - 0%  , Total progress - 0%", 0)]
    public void Reads_makemkv_total_progress(string line, double total)
    {
        var p = ToolProgress.Parse(line);
        Assert.NotNull(p);
        Assert.Equal(ProgressTool.MakeMkv, p!.Tool);
        Assert.Equal(total, p.Percent);
        Assert.Null(p.Eta);
    }

    [Fact]
    public void Reads_handbrake_percent_and_eta()
    {
        var p = ToolProgress.Parse("Encoding: task 1 of 1, 45.67 % (120.50 fps, avg 110.20 fps, ETA 00h05m12s)");
        Assert.NotNull(p);
        Assert.Equal(ProgressTool.HandBrake, p!.Tool);
        Assert.Equal(45.67, p.Percent, 2);
        Assert.Equal(new TimeSpan(0, 5, 12), p.Eta);
    }

    [Fact]
    public void Reads_handbrake_line_without_eta_yet()
    {
        var p = ToolProgress.Parse("Encoding: task 1 of 1, 0.42 %");
        Assert.NotNull(p);
        Assert.Equal(0.42, p!.Percent, 2);
        Assert.Null(p.Eta);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("Saving 6 titles into directory file://C:/Video/X")]
    [InlineData("Current operation: Saving to MKV file")]
    [InlineData("[12:00:01] work: average encoding speed for job is 110.2 fps")]
    public void Other_lines_are_not_progress(string? line) => Assert.Null(ToolProgress.Parse(line));

    [Theory]
    [InlineData(30, "<1m")]
    [InlineData(12 * 60 + 40, "12m")]
    [InlineData(65 * 60, "1h 05m")]
    public void Formats_short_durations(int seconds, string expected) =>
        Assert.Equal(expected, ToolProgress.FormatDuration(TimeSpan.FromSeconds(seconds)));

    [Fact]
    public void Estimates_time_left_once_there_is_enough_to_go_on()
    {
        Assert.Null(ToolProgress.EstimateRemaining(TimeSpan.FromSeconds(10), 50));
        Assert.Null(ToolProgress.EstimateRemaining(TimeSpan.FromMinutes(5), 0.5));
        Assert.Null(ToolProgress.EstimateRemaining(TimeSpan.FromMinutes(5), 100));
        Assert.Equal(TimeSpan.FromMinutes(30), ToolProgress.EstimateRemaining(TimeSpan.FromMinutes(10), 25));
    }
}
