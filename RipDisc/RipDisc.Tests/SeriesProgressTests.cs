using RipDisc.Core;

namespace RipDisc.Tests;

public class SeriesProgressTests
{
    // "1:1,2 2:1" = season 1 discs 1 and 2, season 2 disc 1; "1:" = a season without disc folders
    private static Dictionary<int, SortedSet<int>> Seasons(string text) => text.Split(' ', StringSplitOptions.RemoveEmptyEntries)
        .Select(s => s.Split(':')).ToDictionary(s => int.Parse(s[0]),
            s => new SortedSet<int>(s[1].Split(',', StringSplitOptions.RemoveEmptyEntries).Select(int.Parse)));

    [Theory]
    [InlineData("1:1", 0, 0, 1, 2)]          // one disc: the next one
    [InlineData("1:1,2", 0, 0, 2, 1)]        // two discs: probably the next season
    [InlineData("1:1,2,3", 0, 0, 1, 4)]      // a longer season: carry on
    [InlineData("1:1,2 2:1", 0, 0, 2, 2)]    // as many discs as the season before
    [InlineData("1:1,2 2:1,2", 0, 0, 3, 1)]
    [InlineData("1:1,2,3 2:1,2", 0, 0, 2, 3)]
    [InlineData("1: 2:", 0, 0, 3, 1)]        // whole seasons without disc folders
    [InlineData("1:1,2 2:1,2", 1, 0, 1, 3)]  // the label names the season
    [InlineData("1:1,2 2:1", 0, 2, 2, 2)]    // the label names the disc
    [InlineData("1:1,2", 0, 1, 2, 1)]
    public void Next_GuessesSeasonAndDisc(string have, int labelSeason, int labelDisc, int season, int disc)
    {
        var guess = SeriesProgress.Next(Seasons(have), labelSeason, labelDisc)!;
        Assert.Equal((season, disc), (guess.Season!.Value, guess.Disc));
    }

    [Fact]
    public void Next_NothingToGoOn_OrTheLabelSaysBoth_IsNull()
    {
        Assert.Null(SeriesProgress.Next(Seasons("")));
        Assert.Null(SeriesProgress.Next(Seasons("1:1"), 3, 2));
        Assert.Null(SeriesProgress.Next(Seasons("1:1"), 2, 0));
    }

    [Fact]
    public void Next_OffersTheOtherLikelyDisc_AndSaysWhatItFound()
    {
        Assert.Equal(new DiscGuess(2, 1, "season 1 has discs 1-2", 1, 3), SeriesProgress.Next(Seasons("1:1,2")));
        Assert.Equal(new DiscGuess(null, 3, "you have discs 1-2"), SeriesProgress.Next(Seasons("-1:1,2")));
    }

    [Fact]
    public void Find_LibraryWorkingFolderAndQueue()
    {
        using var temp = new TempDir();
        var config = new RipConfig { TempRoot = temp.Combine("Video") };
        void File_(params string[] parts)
        {
            var file = temp.Combine(parts);
            Directory.CreateDirectory(Path.GetDirectoryName(file)!);
            File.WriteAllText(file, "x");
        }
        var library = OutputLocation.LibraryFolder(OutputLocation.Normalize(temp.Combine("Out")), series: true, bluray: false);
        File_(library, "Show", "Season 0", "extra.mp4");
        File_(library, "Show", "Season 1", "Disc1", "a.mp4");
        Directory.CreateDirectory(Path.Combine(library, "Show", "Season 1", "Disc9")); // empty: a rip that never started
        File_("Video", "Show", "Disc2", "old.mkv");
        File_("Video", "Show", "Season2", "Disc1", "b.mkv");
        new RipQueue(config.QueueFilePath).Append(new QueueEntry { Title = "Show", Series = true, Season = 1, Disc = 2 });
        new RipQueue(config.QueueFilePath).Append(new QueueEntry { Title = "Other", Series = true, Season = 5, Disc = 2 });

        var found = SeriesProgress.Find("Show", temp.Combine("Out"), false, config);

        Assert.Equal(new[] { 1, 2 }, found.Keys.Order());
        Assert.Equal(new[] { 1, 2 }, found[1]);
        Assert.Equal(new[] { 1 }, found[2]);
        Assert.Empty(SeriesProgress.Find("New show", temp.Combine("Out"), false, config));
    }
}
