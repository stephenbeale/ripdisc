using RipDisc.Core;

namespace RipDisc.Tests;

public class OutputPreviewTests
{
    private static readonly RipConfig Config = new() { TempRoot = @"C:\Video", DefaultOutputDrive = "F:" };

    private static string Preview(RipOptions options, bool exists = false) =>
        Text(OutputPreview.Build(options, Config, _ => exists));

    internal static string Text(OutputPreview p) =>
        string.Join("\n", new[] { p.Message, p.Folder, p.FolderExists ? "exists" : "new", p.Working }.Concat(p.Files.Select(f => $"{f.What}: {f.Name}")));

    [Fact]
    public void BlurayFilm_WithYear()
    {
        var text = Preview(new RipOptions { Title = "Little Big Man", Year = "1970", Bluray = true, OutputDrive = "F:" });
        Assert.Contains(@"F:\Bluray\Little Big Man (1970)", text);
        Assert.Contains("Film: Little Big Man (1970)-Feature-BluRay.mp4", text);
        Assert.Contains("Extras: extras\\Little Big Man (1970)-Extra01.mp4", text);
        Assert.Contains("new", text);
        Assert.Contains(@"C:\Video\Little Big Man (removed after encoding)", text);
    }

    [Fact]
    public void SecondDisc_GoesToExtras_AndSaysTheFolderIsThere()
    {
        var text = Preview(new RipOptions { Title = "Heat", Year = "1995", Disc = 2, OutputDrive = "F:" }, exists: true);
        Assert.Contains("Heat (1995)-Extra01.mp4", text);
        Assert.Contains("exists", text);
        Assert.DoesNotContain("-Feature.mp4", text);
    }

    [Fact]
    public void Series_SeasonFolder()
    {
        var text = Preview(new RipOptions { Title = "Extras", Series = true, Season = 2, OutputDrive = "F:", Queue = true });
        Assert.Contains(@"F:\Series\Extras\Season 2\Disc1", text);
        Assert.Contains("Extras-title_t00.mp4", text);
        Assert.Contains("Process queue", text);
    }

    [Theory]
    [InlineData("", "Type a title")]
    [InlineData("AC/DC", "cleaned title")]
    public void NothingToShowYet(string title, string expected) =>
        Assert.Contains(expected, Preview(new RipOptions { Title = title, OutputDrive = "F:" }));
}

public class LibraryNamingTests
{
    [Theory]
    [InlineData("Little Big Man (1970)-Feature.mp4", false, true)]
    [InlineData("Little Big Man (1970)-Feature-BluRay.mp4", false, true)]
    [InlineData("Little Big Man (1970)-title_t01.mp4", false, false)]
    [InlineData("Little Big Man (1970).mp4", true, true)]
    [InlineData("Little Big Man (1970) - BluRay.mkv", true, true)]
    [InlineData("Little Big Man (1970) - pt2.mp4", true, true)]
    [InlineData("Little Big Man (1970)-title_t01.mp4", true, false)]
    [InlineData("Little Big Man (1970)-Feature.mp4", true, false)]
    public void MainFile(string file, bool plex, bool expected) =>
        Assert.Equal(expected, LibraryNaming.IsMainFile(file, "Little Big Man (1970)", plex));

    [Fact]
    public void Plex_PreviewAndPaths()
    {
        var config = new RipConfig { TempRoot = @"C:\Video", LibraryStyle = "plex" };
        var options = new RipOptions { Title = "Little Big Man", Year = "1970", Bluray = true, OutputDrive = "F:" };
        var text = OutputPreviewTests.Text(OutputPreview.Build(options, config, _ => false));
        Assert.Contains("Little Big Man (1970) - BluRay.mp4", text);
        Assert.Contains("Other\\", text);
        Assert.DoesNotContain("Feature", text);
        Assert.Equal(@"F:\Bluray\Little Big Man (1970)\Other", RipPaths.Create(options, config).ExtrasDir);
        Assert.Equal(@"F:\Bluray\Little Big Man (1970)\extras", RipPaths.Create(options, new RipConfig()).ExtrasDir);
    }

    [Theory]
    [InlineData("jellyfin", "plex", true)]
    [InlineData("plex", "jellyfin", false)]
    [InlineData("plex", "", true)]
    [InlineData("jellyfin", "", false)]
    public void PickedStyle_WinsOverTheDefault(string configured, string picked, bool plex)
    {
        var config = new RipConfig { TempRoot = @"C:\Video", LibraryStyle = configured };
        var options = new RipOptions { Title = "Little Big Man", Year = "1970", OutputDrive = "F:", LibraryStyle = picked };
        var text = OutputPreviewTests.Text(OutputPreview.Build(options, config, _ => false));
        Assert.Equal(plex, !text.Contains("-Feature"));
        Assert.EndsWith(plex ? "Other" : "extras", RipPaths.Create(options, config).ExtrasDir);
        Assert.Equal(configured, config.LibraryStyle);
    }

    [Fact]
    public void SaveLibraryStyle_NotWritable_KeepsTheDefault()
    {
        var dir = Path.Combine(Path.GetTempPath(), "ripdisc-style-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var path = Path.Combine(dir, RipConfig.FileName);
            File.WriteAllText(path, "{ }");
            var config = RipConfig.Load(path);
            File.WriteAllText(path, "not json");
            Assert.False(config.SaveLibraryStyle("plex"));
            Assert.False(config.PlexStyle);
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void SaveLibraryStyle_KeepsOtherKeys()
    {
        var dir = Path.Combine(Path.GetTempPath(), "ripdisc-style-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var path = Path.Combine(dir, RipConfig.FileName);
            File.WriteAllText(path, "{ \"tempRoot\": \"C:\\\\Video\", \"movieFolderNaming\": \"title-year\", }");
            var config = RipConfig.Load(path);
            Assert.True(config.SaveLibraryStyle("plex"));
            var again = RipConfig.Load(path);
            Assert.True(again.PlexStyle);
            Assert.Equal("title-year", again.MovieFolderNaming);
        }
        finally { Directory.Delete(dir, true); }
    }
}
