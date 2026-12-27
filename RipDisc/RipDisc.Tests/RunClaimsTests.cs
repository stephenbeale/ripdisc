using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class RunClaimsTests
{
    private readonly RunClaims _claims = new();
    private readonly object _tab1 = new();
    private readonly object _tab2 = new();

    [Fact]
    public void DifferentDrivesAndTitles_BothRun()
    {
        Assert.Null(_claims.TryClaimRip(_tab1, "D:", "Heat", "tab 1"));
        Assert.Null(_claims.TryClaimRip(_tab2, "G:", "Ran", "tab 2"));
        Assert.Equal(new[] { "G:" }, _claims.DrivesInUse(_tab1));
    }

    [Fact]
    public void SameDrive_IsRefusedAndNamesTheOtherTab()
    {
        Assert.Null(_claims.TryClaimRip(_tab1, "D:", "Heat", "tab 1"));
        var why = _claims.TryClaimRip(_tab2, "d:", "Ran", "tab 2");
        Assert.NotNull(why);
        Assert.Contains("tab 1", why);
        Assert.Equal(new[] { "D:" }, _claims.DrivesInUse());
    }

    [Fact]
    public void SameTitle_IsRefusedEvenOnAnotherDrive()
    {
        Assert.Null(_claims.TryClaimRip(_tab1, "D:", "Heat", "tab 1"));
        var why = _claims.TryClaimRip(_tab2, "G:", " heat ", "tab 2");
        Assert.NotNull(why);
        Assert.Contains("tab 1", why);
    }

    private string? ClaimSeries(object tab, string drive, int season, int disc)
    {
        var options = new RipOptions { Title = "Fargo", Series = true, Season = season, Disc = disc };
        return _claims.TryClaimRip(tab, drive, $"Fargo {season} {disc}", "a tab", RipPaths.WorkFolder(options, new RipConfig()));
    }

    [Theory]
    [InlineData(1, 2, true)]  // another disc
    [InlineData(2, 1, true)]  // another season, same disc number
    [InlineData(1, 1, false)] // the same disc
    public void Series_OtherDiscsAndSeasonsRunTogether(int season, int disc, bool allowed)
    {
        Assert.Null(ClaimSeries(_tab1, "D:", 1, 1));
        Assert.Equal(allowed, ClaimSeries(_tab2, "G:", season, disc) == null);
    }

    [Fact]
    public void FinalFolder_IsInUseForOthersUntilChangedOrReleased()
    {
        _claims.TryClaimRip(_tab1, "D:", "x", "tab 1", @"C:\V\x", @"F:\S\Disc3");
        Assert.True(_claims.IsFinalFolderInUse(_tab2, @"f:\s\disc3"));
        Assert.False(_claims.IsFinalFolderInUse(_tab1, @"F:\S\Disc3"));
        _claims.ChangeFinalFolder(_tab1, @"F:\S\Disc4");
        Assert.False(_claims.IsFinalFolderInUse(_tab2, @"F:\S\Disc3"));
        _claims.Release(_tab1);
        Assert.False(_claims.IsFinalFolderInUse(_tab2, @"F:\S\Disc4"));
    }

    [Fact]
    public void Release_FreesTheDriveAndTitle()
    {
        Assert.Null(_claims.TryClaimRip(_tab1, "D:", "Heat", "tab 1"));
        _claims.Release(_tab1);
        Assert.Null(_claims.TryClaimRip(_tab2, "D:", "Heat", "tab 2"));
        Assert.Empty(_claims.DrivesInUse(_tab2));
    }

    [Fact]
    public void ReleaseDrive_FreesTheDriveButKeepsTheTitle()
    {
        Assert.Null(_claims.TryClaimRip(_tab1, "D:", "Heat", "tab 1"));
        _claims.ReleaseDrive(_tab1);
        Assert.Empty(_claims.DrivesInUse(_tab2));
        Assert.NotNull(_claims.TryClaimRip(_tab2, "D:", "Heat", "tab 2"));
        Assert.Null(_claims.TryClaimRip(_tab2, "D:", "Ronin", "tab 2"));
    }

    [Fact]
    public void Queue_OnlyOneTabAtATime_AndDoesNotBlockRips()
    {
        Assert.Null(_claims.TryClaimQueue(_tab1, "tab 1"));
        Assert.NotNull(_claims.TryClaimQueue(_tab2, "tab 2"));
        Assert.Null(_claims.TryClaimRip(_tab2, "D:", "Heat", "tab 2"));
        _claims.Release(_tab1);
        Assert.Null(_claims.TryClaimQueue(new object(), "tab 3"));
    }

    [Fact]
    public void ManyTabs_EachWithItsOwnDrive()
    {
        var owners = Enumerable.Range(0, 20).Select(_ => new object()).ToList();
        for (var i = 0; i < owners.Count; i++)
            Assert.Null(_claims.TryClaimRip(owners[i], $"{(char)('D' + i)}:", $"Title {i}", $"tab {i + 1}"));
        Assert.Equal(19, _claims.DrivesInUse(owners[0]).Count);
    }
}
