using RipDisc.Core;

namespace RipDisc.Tests;

public class AppSettingsTests
{
    [Fact]
    public void MissingOrBrokenFile_MeansAskFirst()
    {
        using var temp = new TempDir();
        var path = temp.Combine("settings.json");
        Assert.False(AppSettings.Load(path).OpenWithoutAsking);
        File.WriteAllText(path, "{ not json");
        Assert.False(AppSettings.Load(path).OpenWithoutAsking);
    }

    [Fact]
    public void Update_KeepsTheOtherSettings()
    {
        using var temp = new TempDir();
        var path = temp.Combine("settings.json");
        AppSettings.Update(path, s => s.OutputDrive = "F:");
        AppSettings.Update(path, s => s.OpenWithoutAsking = true);
        Assert.Equal("F:", AppSettings.Load(path).OutputDrive);
        Assert.True(AppSettings.Load(path).OpenWithoutAsking);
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
        Assert.True(new AppSettings { OpenWithoutAsking = true }.Save(path));
        Assert.True(AppSettings.Load(path).OpenWithoutAsking);
    }
}
