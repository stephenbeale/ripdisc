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

    // As IMDb answers: without the year, the film from 1999 is not among them
    private static TitleLookup Life(List<string>? urls = null) => new((url, _) =>
    {
        urls?.Add(url);
        return Task.FromResult(url.Contains("1999")
            ? Reply(Hit("tt3", "Life", "tvSeries", 1999), Hit("tt1", "Life", "movie", 1999), Hit("tt4", "My Life So Far", "movie", 1999))
            : Reply(Hit("tt5", "Life Is Beautiful", "movie", 1997), Hit("tt2", "Life", "movie", 2017)));
    });

    [Fact]
    public async Task TheYearIsSearchedForToo_AndThatFilmComesFirst()
    {
        var urls = new List<string>();
        var found = await Life(urls).SearchAsync("Life", year: "1999");
        Assert.Equal(new[] { "life%201999.json", "life.json" }, urls.Select(u => u.Split('/').Last()));
        Assert.Equal(new[] { "tt1", "tt3", "tt2" }, found.Take(3).Select(c => c.ImdbId));
        Assert.Equal("tt1", (await Life().SearchAsync("life 1999"))[0].ImdbId);
    }

    [Fact]
    public async Task ACommonName_IsNotPickedForTheUser()
    {
        Assert.Null(TitleLookup.Sure(await Life().SearchAsync("Life"), "Life"));
        // A film and a series of the same name and year
        Assert.Null(TitleLookup.Sure(await Life().SearchAsync("Life", year: "1999"), "Life", "1999"));
        Assert.Null(TitleLookup.Sure(await Life().SearchAsync("Life 1999"), "Life 1999"));
    }

    [Theory]
    [InlineData("Little Big Man", "", "tt1")]
    [InlineData("Little Big Man", "1970", "tt1")]
    [InlineData("Little Big Man", "1999", null)]
    [InlineData("Little Big Man 1970", "", "tt1")]
    [InlineData("Everest", "", null)]
    [InlineData("The Everest", "", null)]
    [InlineData("Everest", "2015", "tt2")]
    [InlineData("everest (2015)", "", "tt2")]
    [InlineData("Wonder Woman 1984", "", "tt3")] // the number is in its name
    [InlineData("Wonder Woman 1984", "2020", "tt3")]
    [InlineData("Heat Wave", "", null)] // two films
    [InlineData("Heat Wave", "1990", "tt4")]
    public void Sure_OnlyWhenNothingElseCouldBeMeant(string title, string year, string? expected)
    {
        var found = TitleLookup.Parse(Reply(Hit("tt1", "Little Big Man", "movie", 1970), Hit("tt2", "Everest", "movie", 2015),
            Hit("tt3", "Wonder Woman 1984", "movie", 2020), Hit("tt4", "Heat Wave", "movie", 1990), Hit("tt5", "Heat Wave", "movie", 2022)));
        Assert.Equal(expected, TitleLookup.Sure(found, title, year)?.ImdbId);
    }

    [Theory]
    [InlineData("\"qid\":\"movie\",\"y\":1999,\"s\":\"Eddie Murphy, Martin Lawrence\"", "Film, with Eddie Murphy, Martin Lawrence")]
    [InlineData("\"qid\":\"tvSeries\",\"y\":1999,\"yr\":\"1999-2001\"", "TV series, 1999-2001")]
    [InlineData("\"y\":1999", "")]
    public void Details_TellTheSameNameApart(string hit, string expected) =>
        Assert.Equal(expected, TitleLookup.Parse("{\"d\":[{\"id\":\"tt1\",\"l\":\"Life\"," + hit + "}]}")[0].Details);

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
