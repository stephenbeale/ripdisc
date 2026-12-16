using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public sealed class DiscTypeTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "ripdisc-disctype-" + Guid.NewGuid().ToString("N"));

    public DiscTypeTests() => Directory.CreateDirectory(_root);

    public void Dispose()
    {
        try { Directory.Delete(_root, recursive: true); } catch (IOException) { }
    }

    [Theory]
    [InlineData("Audio CD")]
    [InlineData("audio cd")]
    [InlineData(" Audio CD ")]
    public void Audio_cd_label_is_an_audio_cd_even_without_a_readable_root(string label)
    {
        Assert.Equal(DiscKind.AudioCd, DiscType.Detect(null, label));
        Assert.Equal(DiscKind.AudioCd, DiscType.Detect(Path.Combine(_root, "missing"), label));
    }

    [Fact]
    public void Cda_track_files_make_an_audio_cd_whatever_the_label()
    {
        File.WriteAllText(Path.Combine(_root, "Track01.cda"), "");
        Assert.Equal(DiscKind.AudioCd, DiscType.Detect(_root, "DIRE_STRAITS"));
    }

    [Fact]
    public void Bdmv_folder_is_a_bluray()
    {
        Directory.CreateDirectory(Path.Combine(_root, "BDMV"));
        Assert.Equal(DiscKind.Bluray, DiscType.Detect(_root, "THE_MATRIX"));
    }

    [Fact]
    public void Video_ts_folder_is_a_dvd()
    {
        Directory.CreateDirectory(Path.Combine(_root, "VIDEO_TS"));
        Assert.Equal(DiscKind.Dvd, DiscType.Detect(_root, "THE_MATRIX"));
    }

    [Fact]
    public void Other_readable_disc_is_data()
    {
        File.WriteAllText(Path.Combine(_root, "readme.txt"), "x");
        Assert.Equal(DiscKind.Data, DiscType.Detect(_root, "BACKUP"));
    }

    [Fact]
    public void No_root_and_no_audio_label_is_unknown()
    {
        Assert.Equal(DiscKind.Unknown, DiscType.Detect(null, null));
        Assert.Equal(DiscKind.Unknown, DiscType.Detect(Path.Combine(_root, "missing"), "THE_MATRIX"));
    }

    [Fact]
    public void Finds_rip_audio_beside_the_ripdisc_checkout()
    {
        var script = Path.Combine(_root, "ripaudio", RipAudioLauncher.ScriptName);
        Directory.CreateDirectory(Path.GetDirectoryName(script)!);
        File.WriteAllText(script, "");
        var exeDir = Path.Combine(_root, "ripdisc", "RipDisc", "RipDisc.WinForms", "bin", "Release");
        Directory.CreateDirectory(exeDir);

        Assert.Equal(script, RipAudioLauncher.FindScript(exeDir));
    }

    [Fact]
    public void No_ripaudio_anywhere_up_the_tree_gives_null()
    {
        var exeDir = Path.Combine(_root, "ripdisc", "bin");
        Directory.CreateDirectory(exeDir);
        // Only checks the levels under the temp root; a real ripaudio above it would be found
        var found = RipAudioLauncher.FindScript(exeDir);
        Assert.True(found == null || !found.StartsWith(_root, StringComparison.OrdinalIgnoreCase));
    }

    [Theory]
    [InlineData("D:", null, "-NoProfile -NoExit -ExecutionPolicy Bypass -File \"C:\\r\\rip-audio.ps1\" -Drive D")]
    [InlineData("g:\\", "", "-NoProfile -NoExit -ExecutionPolicy Bypass -File \"C:\\r\\rip-audio.ps1\" -Drive G")]
    [InlineData("D", "f:", "-NoProfile -NoExit -ExecutionPolicy Bypass -File \"C:\\r\\rip-audio.ps1\" -Drive D -OutputDrive F")]
    public void Builds_powershell_arguments(string drive, string? output, string expected)
    {
        Assert.Equal(expected, RipAudioLauncher.BuildArguments("C:\\r\\rip-audio.ps1", drive, output));
    }

    [Fact]
    public void Builds_a_command_to_paste()
    {
        Assert.Equal(".\\rip-audio.ps1 -Drive D", RipAudioLauncher.BuildCommand(null, "D:", null));
        Assert.Equal("cd \"C:\\r\"; .\\rip-audio.ps1 -Drive G -OutputDrive F", RipAudioLauncher.BuildCommand("C:\\r\\rip-audio.ps1", "G:", "F:"));
    }
}
