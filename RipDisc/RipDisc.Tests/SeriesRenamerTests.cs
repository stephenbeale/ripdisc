using RipDisc.Core;

namespace RipDisc.Tests;

/// <summary>Runs the real rename-series.ps1 in Windows PowerShell on throwaway files.</summary>
public sealed class SeriesRenamerTests : IDisposable
{
    private readonly TempDir _temp = new();
    private readonly SeriesRenamer _renamer;

    public SeriesRenamerTests() => _renamer = new SeriesRenamer(new RipConfig(), _temp.Combine("scripts"));

    public void Dispose() => _temp.Dispose();

    private string Disc(int number, params string[] files)
    {
        var dir = _temp.Combine("Series", "It's a [Test] & Co", "Season 2", $"Disc{number}");
        Directory.CreateDirectory(dir);
        foreach (var file in files)
            File.WriteAllText(Path.Combine(dir, file), file);
        return dir;
    }

    [Theory]
    [InlineData(@"F:\Series\Fargo\Season 1\Disc1", true)]
    [InlineData(@"F:\Series\Fargo\Disc1", true)]
    [InlineData(@"F:\Series\Fargo\Season 0", false)]
    [InlineData(@"F:\DVDs\Series 7 (2001)", false)]
    [InlineData(@"F:\Series", false)]
    public void KnowsASeriesFolder(string path, bool expected) => Assert.Equal(expected, SeriesRenamer.IsSeriesFolder(path));

    [Fact]
    public void EarlierDiscs_AreTheLowerNumberedOnesOfTheSameSeason() => Assert.Equal(new[] { "Disc1" },
        SeriesRenamer.EarlierDiscs(@"F:\Series\Fargo\Season 2\Disc2",
            new[] { @"F:\Series\Fargo\Season 2\Disc1", @"F:\Series\Fargo\Season 2\Disc2", @"F:\Series\Fargo\Season 2\Disc3", @"F:\Series\Fargo\Season 1\Disc1" }));

    [Fact]
    public async Task Preview_ChangesNothing_ThenRename_CarriesOnFromDisc1()
    {
        var one = Disc(1, "t00.mp4", "t01.mp4");
        var two = Disc(2, "t00.mp4", "t01 [x].mp4", "t02.mp4");

        var preview = await _renamer.RunAsync(one, apply: false);
        Assert.Equal(new[] { "It's a [Test] & Co-S02-E01.mp4", "It's a [Test] & Co-S02-E02.mp4" }, preview.Items.Select(i => i.NewName));
        Assert.Equal(new[] { "t00.mp4", "t01.mp4" }, Directory.GetFiles(one).Select(Path.GetFileName).Order());

        Assert.Equal(2, (await _renamer.RunAsync(one, apply: true)).Renamed);
        Assert.Equal("t01.mp4", File.ReadAllText(Path.Combine(one, "It's a [Test] & Co-S02-E02.mp4")));
        Assert.True(File.Exists(Path.Combine(one, "undo-rename.ps1")));

        // The user says one file, with wildcard characters in its name, is an extra
        var report = await _renamer.RunAsync(two, apply: true, kinds: new Dictionary<string, string> { ["t01 [x].mp4"] = "Extra" });
        Assert.Equal(3, report.Renamed);
        Assert.Equal("t02.mp4", File.ReadAllText(Path.Combine(two, "It's a [Test] & Co-S02-E04.mp4")));
        Assert.Single(Directory.GetFiles(_temp.Combine("Series", "It's a [Test] & Co", "Season 0")));
    }

    [Fact]
    public async Task FirstEpisode_CanBeChosen_AndASingleFileWorks()
    {
        var item = Assert.Single((await _renamer.RunAsync(Disc(3, "t00.mp4"), apply: false, startEpisode: 9)).Items);
        Assert.EndsWith("-S02-E09.mp4", item.NewName);
    }

    [Fact]
    public async Task AFileInUse_KeepsItsName_TheOthersAreRenamed_AndItFollowsLater()
    {
        var dir = Disc(1, "t00.mp4", "t01.mp4", "t02.mp4");
        RenameReport report;
        using (File.Open(Path.Combine(dir, "t01.mp4"), FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            report = await _renamer.RunAsync(dir, apply: true);
            Assert.True(FileUse.InUse(report.Locked![0].Path));
            Assert.Contains(FileUse.Programs(report.Locked!.Select(f => f.Path)), n => report.LockedText().Contains($"open in {n}"));
        }
        Assert.False(FileUse.InUse(report.Locked![0].Path));
        Assert.Equal((2, 0), (report.Renamed, report.Failed));
        Assert.Equal(new LockedFile(dir, "t01.mp4", "Episode"), Assert.Single(report.Locked!));
        Assert.Contains("kept its old name: t01.mp4", report.LockedText());
        Assert.Equal("t02.mp4", File.ReadAllText(Path.Combine(dir, "It's a [Test] & Co-S02-E03.mp4")));

        report = await _renamer.RunAsync(dir, apply: true);
        Assert.Equal("", report.LockedText());
        Assert.Equal("t01.mp4", File.ReadAllText(Path.Combine(dir, "It's a [Test] & Co-S02-E02.mp4")));
    }

    [Fact]
    public async Task AnIdInTheFolderName_IsNotInTheFileNames()
    {
        var dir = _temp.Combine("Series", "World (1973) [imdbid-tt0071075]", "Season 1", "Disc1");
        Directory.CreateDirectory(dir);
        File.WriteAllText(Path.Combine(dir, "World (1973)-title_t00.mp4"), "a");
        Assert.Equal(1, (await _renamer.RunAsync(dir, apply: true)).Renamed);
        Assert.True(File.Exists(Path.Combine(dir, "World (1973)-S01-E01.mp4")));
    }

    [Fact]
    public async Task EpisodeNames_TheAnswerFromTheScriptIsRead()
    {
        // Online or not, there is no such series: no names, and the numbers are given as always
        var report = await _renamer.RunAsync(Disc(1, "t00.mp4"), apply: false, episodeNames: true);
        Assert.EndsWith("-S02-E01.mp4", Assert.Single(report.Items).NewName);
        Assert.Null(report.Names!.Show);
        Assert.StartsWith("No episode names", report.Names.Message);
        Assert.Null((await _renamer.RunAsync(Disc(1), apply: false)).Names);
    }

    [Fact]
    public async Task ARunningRip_LeavesOutItsDisc_AndTheLaterOnes()
    {
        var one = Disc(1, "t00.mp4", "t01.mp4");
        var two = Disc(2, "half.mp4");
        var three = Disc(3, "t00.mp4");
        var season = Path.GetDirectoryName(one)!;

        var preview = await _renamer.RunAsync(season, apply: false, busy: new[] { two });
        Assert.All(preview.Items, i => Assert.Equal(one, i.Folder));
        Assert.Equal(new[] { new LeftOutFolder(two, "Ripping"), new LeftOutFolder(three, "After") }, preview.LeftOut);
        Assert.Contains("still saving there: Disc2.", preview.LeftOutText);
        Assert.Contains("still being ripped: Disc3.", preview.LeftOutText);

        Assert.Equal(2, (await _renamer.RunAsync(season, apply: true, busy: new[] { two })).Renamed);
        Assert.Equal("half.mp4", Path.GetFileName(Assert.Single(Directory.GetFiles(two))));
        Assert.Equal("t00.mp4", Path.GetFileName(Assert.Single(Directory.GetFiles(three))));

        // Its own folder: nothing at all
        var own = await _renamer.RunAsync(two, apply: true, busy: new[] { two });
        Assert.Equal(0, own.Renamed);
        Assert.Empty(own.Items);

        // The rip has finished: the rest follows on
        var rest = await _renamer.RunAsync(season, apply: true);
        Assert.Equal(2, rest.Renamed);
        Assert.Equal("", rest.LeftOutText);
        Assert.True(File.Exists(Path.Combine(three, "It's a [Test] & Co-S02-E04.mp4")));
    }

    [Fact]
    public async Task MissingFolder_SaysSo()
    {
        var problem = await Assert.ThrowsAsync<InvalidOperationException>(() => _renamer.RunAsync(_temp.Combine("nowhere"), apply: false));
        Assert.Contains("Folder not found", problem.Message);
    }
}
