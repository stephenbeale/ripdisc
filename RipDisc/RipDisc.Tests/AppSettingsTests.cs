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
    public void TheChoiceIsRemembered()
    {
        using var temp = new TempDir();
        var path = temp.Combine("new folder", "settings.json");
        Assert.True(new AppSettings { OpenFolderWhenDone = false }.Save(path));
        Assert.False(AppSettings.Load(path).OpenFolderWhenDone);
    }
}
