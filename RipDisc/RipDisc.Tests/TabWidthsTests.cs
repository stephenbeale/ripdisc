using RipDisc.Core;

namespace RipDisc.Tests;

public class TabWidthsTests
{
    [Theory]
    [InlineData("100,200,150", 500, "100,200,150")] // room for all
    [InlineData("100,260,260", 460, "100,180,180")] // the long names give way
    [InlineData("200,200", 200, "100,100")]
    [InlineData("200,200,200", 60, "30,30,30")] // never narrower
    [InlineData("200", -50, "30")]
    [InlineData("", 500, "")]
    public void Fit_CutsOnlyTheWidest(string wanted, int available, string expected) =>
        Assert.Equal(expected, string.Join(',', TabWidths.Fit(wanted.Split(',', StringSplitOptions.RemoveEmptyEntries).Select(int.Parse).ToList(), available, 30)));

    [Theory]
    [InlineData("New rip (D:)", "New rip (D:)")]
    [InlineData("7% Life (D:)", "100% Life (D:)")]
    [InlineData("\u25B6 Life (D:)", "100% Life (D:)")]
    [InlineData("\u2713 Life (D:)", "100% Life (D:)")]
    [InlineData("STALLED Life (D:)", "100% Life (D:)")]
    [InlineData("101 Dalmatians", "101 Dalmatians")]
    public void Room_IsTheSameFromStartToFinish(string caption, string expected) => Assert.Equal(expected, TabWidths.Room(caption));
}
