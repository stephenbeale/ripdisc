using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class FormSummaryTests
{
    [Fact]
    public void DriveLetters_ReadWindowsBits() => Assert.Equal(new[] { "D:", "G:" }, DriveLetters.FromMask(8 | 64));

    [Theory]
    [InlineData("", "", false, 1, 1, "No title yet")]
    [InlineData("The Lion King", "1994", false, 1, 1, "The Lion King (1994)")]
    [InlineData("Dances with Wolves", "", false, 1, 2, "Disc 2, Dances with Wolves")]
    [InlineData("The World at War", "1973", true, 2, 1, "S2 D1, The World at War (1973)")]
    [InlineData("The World at War", "", true, null, 3, "D3, The World at War")]
    public void Title_SaysWhatWillBeRipped(string title, string year, bool series, int? season, int disc, string expected) =>
        Assert.Equal(expected, FormSummary.Title(title, year, series, season, disc));

    [Fact]
    public void SaveTo_NamesThePlaceAndTheChoices()
    {
        Assert.Equal("Elements (F:), Standard, Jellyfin", FormSummary.SaveTo("Elements (F:)", false, EncodeQuality.Standard, false, false));
        Assert.Equal("No drive picked, High, Blu-ray, encode later, Plex", FormSummary.SaveTo("", true, EncodeQuality.High, true, true));
    }

    [Fact]
    public void OpenQuestion_SaysWhatWasDoneAndWhere()
    {
        var n = Environment.NewLine;
        Assert.Equal($@"7 file(s) renamed.{n}{n}F:\Series\Show\Disc1{n}{n}Open the renamed files now?",
            FormSummary.OpenQuestion("7 file(s) renamed.", new[] { @"F:\Series\Show\Disc1" }, "renamed"));
        Assert.EndsWith("Open the 2 folders of finished files now?", FormSummary.OpenQuestion("Done.", new[] { "a", "b" }, "finished"));
    }

    [Theory]
    [InlineData("G:", " ", "", 0, 0, "name from the disc, G:")]
    [InlineData("G:", "Complete French", "Teach Yourself", 2, 8, "Disc 2 of 8, Complete French - Teach Yourself, G:")]
    [InlineData("", "Live", "", 2, 0, "Disc 2, Live")]
    public void Cd_SaysWhatIsRipped(string drive, string title, string artist, int disc, int discs, string expected) =>
        Assert.Equal(expected, FormSummary.Cd(drive, title, artist, disc, discs));
}
