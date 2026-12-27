using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class FolderNameTests
{
    [Theory]
    [InlineData("<History Of David Copperfield>", "History Of David Copperfield")]
    [InlineData("AC/DC: Live", "AC DC Live")]
    [InlineData("What?  Now*|", "What Now")]
    [InlineData("W.", "W")]
    [InlineData("Heat", "Heat")]
    [InlineData("\"Quoted\" Title", "Quoted Title")]
    [InlineData("<>", "")]
    public void Clean_DropsCharactersFolderNamesCannotHold(string typed, string expected)
    {
        Assert.Equal(expected, FolderName.Clean(typed));
    }

    [Fact]
    public void IsSafe_OnlyForTitlesThatNeedNoChange()
    {
        Assert.True(FolderName.IsSafe("Million Dollar Baby (2004)"));
        Assert.False(FolderName.IsSafe("AC/DC"));
        Assert.False(FolderName.IsSafe("Ends with dot."));
    }
}
