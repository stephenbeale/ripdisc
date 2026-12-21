using RipDisc.Core;

namespace RipDisc.Tests;

public class OutputPreviewTests
{
    private static readonly RipConfig Config = new() { TempRoot = @"C:\Video", DefaultOutputDrive = "F:" };

    private static string Preview(RipOptions options, bool exists = false) =>
        string.Join("\n", OutputPreview.Build(options, Config, _ => exists));

    [Fact]
    public void BlurayFilm_WithYear()
    {
        var text = Preview(new RipOptions { Title = "Little Big Man", Year = "1970", Bluray = true, OutputDrive = "F:" });
        Assert.Contains(@"F:\DVDs\Little Big Man (1970)\", text);
        Assert.Contains("Little Big Man (1970)-Feature-BluRay.mp4", text);
        Assert.Contains("extras\\", text);
        Assert.Contains("new folder", text);
        Assert.Contains(@"C:\Video\Little Big Man\ (removed after encoding)", text);
    }

    [Fact]
    public void SecondDisc_GoesToExtras_AndSaysTheFolderIsThere()
    {
        var text = Preview(new RipOptions { Title = "Heat", Year = "1995", Disc = 2, OutputDrive = "F:" }, exists: true);
        Assert.Contains("Heat (1995)-Special Features-title_t00.mp4", text);
        Assert.Contains("already there", text);
        Assert.DoesNotContain("-Feature.mp4", text);
    }

    [Fact]
    public void Series_SeasonFolder()
    {
        var text = Preview(new RipOptions { Title = "Extras", Series = true, Season = 2, OutputDrive = "F:", Queue = true });
        Assert.Contains(@"F:\Series\Extras\Season 2\", text);
        Assert.Contains("Extras-title_t00.mp4", text);
        Assert.Contains("Process queue", text);
    }

    [Theory]
    [InlineData("", "Type a title")]
    [InlineData("AC/DC", "cleaned title")]
    public void NothingToShowYet(string title, string expected) =>
        Assert.Contains(expected, Preview(new RipOptions { Title = title, OutputDrive = "F:" }));
}
