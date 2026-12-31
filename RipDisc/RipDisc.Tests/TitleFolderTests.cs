using RipDisc.Core;

namespace RipDisc.Tests;

public sealed class TitleFolderTests : IDisposable
{
    private readonly string _root = Directory.CreateTempSubdirectory("ripdisc-folder-").FullName;
    public void Dispose() => Directory.Delete(_root, recursive: true);
    private void Have(params string[] folders) { foreach (var f in folders) Directory.CreateDirectory(Path.Combine(_root, f)); }

    [Theory]
    [InlineData("tt0071075", false, "[imdbid-tt0071075]")]
    [InlineData("tt0071075", true, "{imdb-tt0071075}")]
    [InlineData("", false, "")]
    [InlineData("nonsense", false, "")]
    public void IdTag_AsTheServerReadsIt(string id, bool plex, string expected) => Assert.Equal(expected, MovieFolder.IdTag(id, plex));

    [Theory]
    [InlineData("X (1973) [imdbid-tt1]", "X (1973)")]
    [InlineData("X {imdb-tt1}", "X")]
    [InlineData("X [tmdbid-13943]", "X")]
    [InlineData("X [Director's Cut]", "X [Director's Cut]")]
    public void WithoutId_TakesOffOnlyAnId(string folder, string expected) => Assert.Equal(expected, MovieFolder.WithoutId(folder));

    [Theory]
    // What is entered is the name, when nothing is there
    [InlineData("", "1973", "", "World (1973)", null)]
    [InlineData("", "1973", "tt1", "World (1973) [imdbid-tt1]", null)]
    [InlineData("", "", "tt1", "World [imdbid-tt1]", null)]
    // Nothing entered: the folder there is used
    [InlineData("World (1973)", "", "", "World (1973)", null)]
    [InlineData("World (1973) [imdbid-tt1]", "", "", "World (1973) [imdbid-tt1]", null)]
    // There under another name: both, for the user to choose
    [InlineData("World", "1973", "", "World (1973)", "World")]
    [InlineData("World (1973)", "1973", "tt1", "World (1973) [imdbid-tt1]", "World (1973)")]
    [InlineData("World (1973) [imdbid-tt1]", "1973", "", "World (1973) [imdbid-tt1]", null)]
    // Another year is another series
    [InlineData("World (1942)", "1973", "", "World (1973)", null)]
    [InlineData("World|World (1973)", "1973", "", "World (1973)", null)]
    public void Choose_ForASeries(string there, string year, string id, string folder, string? other)
    {
        Have(there.Split('|', StringSplitOptions.RemoveEmptyEntries));
        Assert.Equal((folder, other), MovieFolder.Choose(_root, "World", year, id, plex: false, series: true));
    }

    [Fact]
    public void Choose_AFilmWithoutAYearMayBeAnotherFilm()
    {
        Have("Scarface");
        Assert.Equal(("Scarface (1932) [imdbid-tt1]", (string?)null), MovieFolder.Choose(_root, "Scarface", "1932", "tt1", plex: false, series: false));
    }

    [Theory]
    [InlineData("", "", true, "World", null)]
    [InlineData("", "tt1", true, "World [imdbid-tt1]", null)]
    [InlineData("", "", false, "World", null)]
    [InlineData("", "tt1", false, "World [imdbid-tt1]", null)]
    // The folder there is used, so leaving the year out does not split a title over two folders
    [InlineData("World", "", true, "World", null)]
    [InlineData("World (1973)", "", true, "World (1973)", null)]
    [InlineData("World (1973)", "", false, "World (1973)", null)]
    [InlineData("World (1973) [imdbid-tt1]", "tt1", true, "World (1973) [imdbid-tt1]", null)]
    [InlineData("World (1973)", "tt1", true, "World [imdbid-tt1]", "World (1973)")]
    // Another year is another film or series: never its folder
    [InlineData("World (1942)", "", true, "World", null)]
    [InlineData("World (1942)", "", false, "World", null)]
    [InlineData("World (1942)", "tt1", false, "World [imdbid-tt1]", null)]
    public void Choose_WithTheYearLeftOut(string there, string id, bool series, string folder, string? other)
    {
        Have(there.Split('|', StringSplitOptions.RemoveEmptyEntries));
        Assert.Equal((folder, other), MovieFolder.Choose(_root, "World", "1973", id, plex: false, series, addYear: false));
    }

    [Fact]
    public void AddYear_IsOnUntilTurnedOff_AndIsRemembered()
    {
        var path = Path.Combine(_root, "settings.json");
        Assert.True(AppSettings.Load(path).AddYear);
        AppSettings.Update(path, s => s.AddYear = false);
        Assert.False(AppSettings.Load(path).AddYear);
    }

    [Fact]
    public void SeriesFolder_HasTheId_AndItsFilesDoNot()
    {
        var options = new RipOptions { Title = "World", Folder = "World (1973) [imdbid-tt1]", Series = true, Season = 2, Disc = 1, OutputDrive = _root };
        Assert.Equal(Path.Combine(_root, "World (1973) [imdbid-tt1]", "Season 2", "Disc1"), RipPaths.Create(options, new RipConfig()).FinalOutputDir);
        Assert.Equal("World (1973)-title_t00.mp4", OutputPreview.Build(options, new RipConfig()).Files[0].Name.Split(',')[0]);
        Assert.Equal("World", new RipOptions { Title = "World" }.SeriesName);
    }

    [Fact]
    public void SeriesProgress_LooksInTheFolderInUse()
    {
        var disc = Path.Combine(_root, "World (1973)", "Season 1", "Disc1");
        Directory.CreateDirectory(disc);
        File.WriteAllText(Path.Combine(disc, "a.mp4"), "");
        var config = new RipConfig { TempRoot = Path.Combine(_root, "work") };
        Assert.Empty(SeriesProgress.Find("World", _root, false, config));
        Assert.Equal(new[] { 1 }, SeriesProgress.Find("World", _root, false, config, "World (1973)")[1]);
    }
}
