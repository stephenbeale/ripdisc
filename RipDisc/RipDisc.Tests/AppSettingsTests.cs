using RipDisc.Core;

namespace RipDisc.Tests;

public class AppSettingsTests
{
    [Fact]
    public void MissingOrBrokenFile_MeansOpenTheFolder()
    {
        using var temp = new TempDir();
        var path = temp.Combine("settings.json");
        Assert.True(AppSettings.Load(path).OpenFolderWhenDone);
        File.WriteAllText(path, "{ not json");
        Assert.True(AppSettings.Load(path).OpenFolderWhenDone);
    }

    [Fact]
    public void Update_KeepsTheOtherSettings()
    {
        using var temp = new TempDir();
        var path = temp.Combine("settings.json");
        AppSettings.Update(path, s => s.OutputDrive = "F:");
        AppSettings.Update(path, s => s.OpenFolderWhenDone = false);
        Assert.Equal("F:", AppSettings.Load(path).OutputDrive);
        Assert.False(AppSettings.Load(path).OpenFolderWhenDone);
    }

    [Fact]
    public void OutputDrive_IsOfferedOnce_AndNotWhenItIsTheDefault()
    {
        var settings = new AppSettings { DeclinedOutputDrives = { "C:" } };
        Assert.True(settings.ShouldOfferOutputDrive("F:", "E:"));
        Assert.False(settings.ShouldOfferOutputDrive("e:", "E:"));
        Assert.False(settings.ShouldOfferOutputDrive("C:", "E:"));
    }

    [Fact]
    public void TheChoiceIsRemembered()
    {
        using var temp = new TempDir();
        var path = temp.Combine("new folder", "settings.json");
        Assert.True(new AppSettings { OpenFolderWhenDone = false }.Save(path));
        Assert.False(AppSettings.Load(path).OpenFolderWhenDone);
    }
}
