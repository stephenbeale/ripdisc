using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class HelpTopicsTests
{
    [Theory]
    [InlineData("rename", HelpAction.RenameEpisodes)]
    [InlineData("REN", HelpAction.RenameEpisodes)]
    [InlineData("rebane", HelpAction.RenameEpisodes)]
    [InlineData("where us rename", HelpAction.RenameEpisodes)]
    [InlineData("how do I rename episodes?", HelpAction.RenameEpisodes)]
    [InlineData("mkv", HelpAction.TemporaryFiles)]
    [InlineData("temp folder", HelpAction.TemporaryFiles)]
    [InlineData("blu-ray", HelpAction.Bluray)]
    [InlineData("bluray", HelpAction.Bluray)]
    [InlineData("plex", HelpAction.LibraryStyle)]
    [InlineData("qualtiy", HelpAction.Quality)]
    [InlineData("music", HelpAction.MusicCd)]
    [InlineData("dark", HelpAction.Look)]
    [InlineData("error", HelpAction.Logs)]
    [InlineData("stop", HelpAction.CancelRip)]
    [InlineData("license", HelpAction.About)]
    public void Search_PutsTheRightOneFirst(string typed, HelpAction expected) =>
        Assert.Equal(expected, HelpTopics.Search(typed)[0].Action);

    [Theory]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("?")]
    public void Search_NothingTyped_ListsEverything(string typed) => Assert.Equal(HelpTopics.All, HelpTopics.Search(typed));

    [Fact]
    public void Search_NothingLikeIt_IsEmpty() => Assert.Empty(HelpTopics.Search("xylophone"));

    [Fact]
    public void All_HasEveryActionOnce_AndEachIsFoundByItsName()
    {
        Assert.Equal(Enum.GetValues<HelpAction>().Order(), HelpTopics.All.Select(t => t.Action).Order());
        Assert.All(HelpTopics.All, t => Assert.Contains(t, HelpTopics.Search(t.Name)));
    }
}
