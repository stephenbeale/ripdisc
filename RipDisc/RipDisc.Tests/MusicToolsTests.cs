using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public sealed class MusicToolsTests : IDisposable
{
    private readonly string _root = Directory.CreateTempSubdirectory("ripdisc-music-").FullName;

    public void Dispose() => Directory.Delete(_root, recursive: true);

    private string Put(params string[] parts)
    {
        var file = Path.Combine(parts.Prepend(_root).ToArray());
        Directory.CreateDirectory(Path.GetDirectoryName(file)!);
        File.WriteAllText(file, "");
        return file;
    }

    [Fact]
    public void Find_NothingInstalled() => Assert.Equal(new MusicTools(null, null), MusicTools.Find("", _root));

    [Fact]
    public void Find_JustInstalledByWinget_NotOnThePathYet()
    {
        var cyanrip = Put("Microsoft", "WinGet", "Packages", "cyanreg.cyanrip_Source", "cyanrip.exe");
        Put("Microsoft", "WinGet", "Packages", "Xiph.FLAC_Source", "flac-1.5.0-win", "Win32", "metaflac.exe");
        var metaflac = Put("Microsoft", "WinGet", "Packages", "Xiph.FLAC_Source", "flac-1.5.0-win", "Win64", "metaflac.exe");
        var tools = MusicTools.Find(@"C:\nowhere", _root);
        Assert.Equal(new MusicTools(cyanrip, metaflac), tools);
        Assert.Equal($@"{Path.GetDirectoryName(cyanrip)};{Path.GetDirectoryName(metaflac)};C:\Windows", tools.PathFor(@"C:\Windows"));
    }

    [Fact]
    public void Find_ThePathComesFirst()
    {
        var onPath = Put("tools", "cyanrip.exe");
        Put("Microsoft", "WinGet", "Links", "cyanrip.exe");
        Assert.Equal(onPath, MusicTools.Find(Path.Combine(_root, "tools"), _root).CyanRip);
    }

    [Fact]
    public void ScriptToRun_NoRipaudioOnThePc_UsesThePackedOne()
    {
        var script = RipAudioLauncher.ScriptToRun(null, _root, null, Path.Combine(_root, "packed"));
        Assert.Equal(Path.Combine(_root, "packed", "ripaudio", "rip-audio.ps1"), script);
        Assert.True(RipAudioLauncher.SupportsMusicTab(script!));
        Assert.True(File.Exists(Path.Combine(_root, "packed", "ripaudio", "search-metadata.ps1")));
    }

    [Fact]
    public void ScriptToRun_OwnRipaudio_OnlyWhenNewEnough()
    {
        var own = Put("ripaudio", "rip-audio.ps1");
        Assert.NotEqual(own, RipAudioLauncher.ScriptToRun(own, _root, null, Path.Combine(_root, "packed")));
        File.WriteAllText(own, "param([switch]$Unattended, [switch]$Audiobook, [string]$OutputFolder, [string]$DiscInfo) $script:SetDisc = 0");
        Assert.Equal(own, RipAudioLauncher.ScriptToRun(own, _root, null, Path.Combine(_root, "packed")));
    }
}
