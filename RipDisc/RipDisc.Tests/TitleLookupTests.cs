using RipDisc.Core;

namespace RipDisc.Tests;

public class TitleLookupTests
{
    private static TitleCandidate WithPicture(string title, string year, bool series, string url) => new(title, year, series, !series, "tt1") { PosterUrl = url };

    [Theory]
    [InlineData("The Lion King", "", false, "1994")]
    [InlineData("the lion king", "2019", false, "2019")] // the year decides between two of a name
    [InlineData("The Lion King (2019)", "", false, "2019")]
    [InlineData("The Lion King", "1950", false, null)]
    [InlineData("The Lion King", "", true, "series")]
    [InlineData("The Lion", "", false, null)]
    [InlineData("", "", false, null)]
    public void WithPoster_OnlyForTheSameTitle(string title, string year, bool series, string? expected)
    {
        var found = new[]
        {
            TitleCandidate.Plain("The Lion King"), WithPicture("The Lion King", "1994", false, "1994"),
            WithPicture("The Lion King", "2019", false, "2019"), WithPicture("The Lion King", "2001", true, "series")
        };
        Assert.Equal(expected, TitleLookup.WithPoster(found, title, year, series)?.PosterUrl);
        // The Suggested list also holds the first match without its year
        Assert.Equal(expected, TitleLookup.WithPoster(TitleLookup.Choices("The Lion King", found.Skip(1).ToList()), title, year, series)?.PosterUrl);
    }

    [Fact]
    public void Parse_KeepsASmallPoster_FromImdbsPictureServerOnly()
    {
        static string Url(string image) => TitleLookup.Parse($$"""{"d":[{"id":"tt1","l":"X","qid":"movie","y":1994{{image}}}]}""")[0].PosterUrl;
        Assert.Equal("https://m.media-amazon.com/images/M/A@._V1_UX140_.jpg", Url(""","i":{"imageUrl":"https://m.media-amazon.com/images/M/A@._V1_.jpg"}"""));
        Assert.Equal("", Url(""","i":{"imageUrl":"https://example.com/A@._V1_.jpg"}"""));
        Assert.Equal("", Url(""));
    }

    private static string Hit(string id, string title, string type, int year) =>
        $"{{\"id\":\"{id}\",\"l\":\"{title}\",\"qid\":\"{type}\",\"y\":{year},\"s\":\"Someone\"}}";
    private static string Reply(params string[] hits) => $"{{\"d\":[{string.Join(",", hits)}]}}";

    [Fact]
    public async Task LabelWithoutApostrophe_FindsTheFilm_AndPutsItFirst()
    {
        var urls = new List<string>();
        var lookup = new TitleLookup((url, _) =>
        {
            urls.Add(url);
            return Task.FromResult(url.Contains("%27")
                ? Reply(Hit("tt1", "New Years Eve", "short", 2020), Hit("tt2", "New Year's Eve", "movie", 2011))
                : Reply(Hit("tt1", "New Years Eve", "short", 2020)));
        });

        var found = await lookup.SearchAsync("New Years Eve");

        Assert.Equal(2, urls.Count);
        Assert.Equal("New Year's Eve (2011) [tt2]", found[0].ToString());
        Assert.True(TitleLookup.IsSameFilm(found[0], "New Years Eve"));
        Assert.Equal(2, found.Count);
    }

    [Fact]
    public async Task FilmFoundFirstTime_SearchesOnce()
    {
        var calls = 0;
        var lookup = new TitleLookup((_, _) => { calls++; return Task.FromResult(Reply(Hit("tt1", "Little Big Man", "movie", 1970))); });
        Assert.Equal("1970", (await lookup.SearchAsync("Little Big Man"))[0].Year);
        Assert.Equal(1, calls);
    }

    [Fact]
    public async Task SameNameShortOrSeries_IsNotTheSameFilm()
    {
        var lookup = new TitleLookup((_, _) => Task.FromResult(Reply(Hit("tt1", "Slow Dance", "tvSeries", 2005), Hit("tt2", "Slow Dance", "short", 2014))));
        var found = await lookup.SearchAsync("Slow Dance");
        Assert.DoesNotContain(found, c => TitleLookup.IsSameFilm(c, "Slow Dance"));
        Assert.True(found[0].IsSeries);
    }

    [Theory]
    [InlineData("not json")]
    [InlineData("[]")]
    [InlineData("{\"d\":[{\"id\":\"nm1\",\"l\":\"A Person\"},{\"id\":\"tt1\",\"l\":\"Game\",\"qid\":\"videoGame\"},7]}")]
    public void Parse_IgnoresWhatIsNotATitle(string json) => Assert.Empty(TitleLookup.Parse(json));

    [Fact]
    public void Shown_AsTitleYearAndIdOnly()
    {
        Assert.Equal("Slow Dance (2005) [tt1]", TitleLookup.Parse(Reply(Hit("tt1", "Slow Dance", "tvSeries", 2005)))[0].ToString());
        Assert.Equal("Slow Dance [tt3]", TitleLookup.Parse("{\"d\":[{\"id\":\"tt3\",\"l\":\"Slow Dance\",\"qid\":\"movie\",\"s\":\"Someone\"}]}")[0].ToString());
        Assert.Equal("Slow Dance", TitleCandidate.Plain("Slow Dance").ToString());
    }

    [Fact]
    public void Choices_Title_WithYear_WithId_WithBoth_ThenOtherMatches()
    {
        var found = TitleLookup.Parse(Reply(Hit("tt1", "The Lion King", "movie", 1994), Hit("tt2", "The Lion King", "movie", 2019)));
        Assert.Equal(new[] { "The Lion King", "The Lion King (1994)", "The Lion King [tt1]", "The Lion King (1994) [tt1]", "The Lion King (2019) [tt2]" },
            TitleLookup.Choices("The Lion King", found).Select(c => c.ToString()));
    }

    [Fact]
    public void LeadingWords_StopsAtLabelCodes() =>
        Assert.Equal("michael collins", TitleLookup.LeadingWords("michael collins b 16x9lb pal 1"));
}

public class MovieFolderTests
{
    [Theory]
    [InlineData("Heat", "1995", "Heat (1995)")]
    [InlineData("Heat", "", "Heat")]
    [InlineData("Heat (1995)", "1995", "Heat (1995)")]
    [InlineData("Michael Collins (1996)-extras", "1996", "Michael Collins (1996)-extras")]
    public void Name_AddsTheYearOnce(string title, string year, string expected) => Assert.Equal(expected, MovieFolder.Name(title, year));

    [Fact]
    public void FindExisting_OnlyWhenThereIsExactlyOne()
    {
        using var temp = new TempDir();
        Assert.Null(MovieFolder.FindExisting(temp.Path, "Scarface"));
        Directory.CreateDirectory(temp.Combine("Scarface (1932)"));
        Directory.CreateDirectory(temp.Combine("Scarface Returns (1999)"));
        Assert.Equal("Scarface (1932)", MovieFolder.FindExisting(temp.Path, "Scarface"));
        Directory.CreateDirectory(temp.Combine("Scarface (1983)"));
        Assert.Null(MovieFolder.FindExisting(temp.Path, "Scarface"));
    }

    [Fact]
    public void Paths_FilmWithAYear()
    {
        var paths = RipPaths.Create(new RipOptions { Title = "Heat", Year = "1995", OutputDrive = "Q:" }, new RipConfig());
        Assert.Equal(@"Q:\DVDs\Heat (1995)", paths.FinalOutputDir);
    }

    [Theory]
    [InlineData("{\"movieFolderNaming\":\"title-year\"}", true)]
    [InlineData("{\"movieFolderNaming\":\"title-year\",\"askFolderYear\":false}", false)]
    [InlineData("{}", false)]
    public void Config_SaysWhetherToAsk(string json, bool expected) => Assert.Equal(expected, RipConfig.Parse(json).AskForYear);
}
