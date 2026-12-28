using RipDisc.Core;

namespace RipDisc.Tests;

public class WorkFolderTests
{
    private static readonly RipConfig Config = new() { TempRoot = @"C:\Video", DefaultOutputDrive = "F:" };

    [Theory]
    [InlineData("", @"C:\Video\Extras\Season2\Disc1")]
    [InlineData(@"E:\Temp", @"E:\Temp\Extras\Season2\Disc1")]
    [InlineData(@"E:\", @"E:\Extras\Season2\Disc1")] // a whole drive
    public void PickedFolder_HoldsTheMkvs_LogsAndQueueStay(string picked, string expected)
    {
        var options = new RipOptions { Title = "Extras", Series = true, Season = 2, WorkRoot = picked };
        Assert.Equal(expected, RipPaths.WorkFolder(options, Config));
        Assert.Equal(expected, RipPaths.Create(options, Config).MakeMkvOutputDir);
        Assert.Contains(expected, OutputPreview.Build(options, Config, _ => false).Working);
        Assert.Equal(@"C:\Video\logs", Config.LogDirectory);
        Assert.Equal(@"C:\Video\handbrake-queue.json", Config.QueueFilePath);
    }

    [Theory]
    [InlineData(@"F:\Films\Heat", @"F:\Films\Heat", true)]
    [InlineData(@"F:\Films\Heat\Disc2", @"F:\Films\heat", true)]
    [InlineData(@"F:\Films", @"F:\Films\Heat", true)]
    [InlineData(@"F:\Temp\Heat", @"F:\Films\Heat", false)]
    [InlineData(@"F:\Films\Heat 2", @"F:\Films\Heat", false)]
    public void TemporaryAndFinishedFiles_MayNotShareAFolder(string work, string final, bool refused) =>
        Assert.Equal(refused, RipPaths.WorkFolderProblem(work, final, _ => true) != null);

    [Fact]
    public void DriveNotConnected_IsSaid() =>
        Assert.Contains("(Q:) is not connected", RipPaths.WorkFolderProblem(@"Q:\Temp\Heat", @"F:\DVDs\Heat", _ => false));

    [Fact]
    public void Default_IsRememberedByTheApp()
    {
        using var temp = new TempDir();
        var path = temp.Combine("settings.json");
        Assert.Null(AppSettings.Load(path).WorkRoot);
        Assert.True(AppSettings.Update(path, s => s.WorkRoot = @"E:\Temp"));
        Assert.Equal(@"E:\Temp", AppSettings.Load(path).WorkRoot);
    }

    [Fact]
    public void DiscGuess_LooksInThePickedFolder()
    {
        using var temp = new TempDir();
        Directory.CreateDirectory(temp.Combine("Mkv", "Extras", "Season1", "Disc1"));
        File.WriteAllText(temp.Combine("Mkv", "Extras", "Season1", "Disc1", "a_t00.mkv"), "x");
        var config = new RipConfig { TempRoot = temp.Combine("Video") };
        Assert.Empty(SeriesProgress.Find("Extras", temp.Combine("Out"), false, config));
        Assert.Equal(new[] { 1 }, SeriesProgress.Find("Extras", temp.Combine("Out"), false, config, null, temp.Combine("Mkv"))[1]);
    }
}
