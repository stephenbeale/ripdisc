using RipDisc.Core;

namespace RipDisc.Tests;

public class OutputLocationTests
{
    private static string Final(string output, Action<RipOptions>? change = null)
    {
        var options = new RipOptions { Title = "Heat", Year = "1995", OutputDrive = output };
        change?.Invoke(options);
        return RipPaths.Create(options, new RipConfig()).FinalOutputDir;
    }

    [Theory]
    [InlineData("Q:", @"Q:\DVDs\Heat (1995)")]
    [InlineData(@"Q:\", @"Q:\DVDs\Heat (1995)")]
    [InlineData(@"Q:\My Films", @"Q:\My Films\Heat (1995)")]
    [InlineData(@"Q:\My Films\", @"Q:\My Films\Heat (1995)")]
    [InlineData("Q:/Films/Crime", @"Q:\Films\Crime\Heat (1995)")]
    public void Film(string output, string expected) => Assert.Equal(expected, Final(output));

    [Fact]
    public void Series_GoesStraightIntoAPickedFolder() =>
        Assert.Equal(@"Q:\TV\Fargo\Season 2\Disc1", Final(@"Q:\TV", o => { o.Title = "Fargo"; o.Series = true; o.Season = 2; }));

    [Theory]
    [InlineData(@"Q:\TV", "Q:")]
    [InlineData("Q", "Q:")]
    public void DriveOf(string location, string expected) => Assert.Equal(expected, OutputLocation.DriveOf(location));
}

public class DriveLetterTests
{
    [Theory]
    [InlineData("F", "F:")]
    [InlineData("F:", "F:")]
    [InlineData(@"F:\", "F:")]
    [InlineData("F::", "F:")]
    [InlineData(" F ", "F:")]
    [InlineData(@" F:\ ", "F:")]
    public void Normalize_GivesExactlyOneColon(string input, string expected)
    {
        Assert.Equal(expected, DriveLetter.Normalize(input));
    }

    [Theory]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData(@":\")]
    public void Normalize_RejectsEmpty(string input)
    {
        Assert.Throws<ArgumentException>(() => DriveLetter.Normalize(input));
    }
}

public class TitleValidatorTests
{
    [Theory]
    [InlineData("Fargo Season 1", "Season N")]
    [InlineData("Fargo Series 2", "Series N")]
    [InlineData("Fargo Disc 2", "Disc N")]
    [InlineData("Fargo S01E01", "episode code")]
    public void Series_FlagsMisplacedMetadata(string title, string expectedFragment)
    {
        var warnings = TitleValidator.GetMisplacedMetadataWarnings(title, series: true);
        Assert.Contains(warnings, w => w.Contains(expectedFragment));
    }

    [Fact]
    public void Series_CleanTitle_HasNoWarnings()
    {
        Assert.Empty(TitleValidator.GetMisplacedMetadataWarnings("Fargo", series: true));
    }

    [Fact]
    public void Movie_IsNeverWarned()
    {
        Assert.Empty(TitleValidator.GetMisplacedMetadataWarnings("Ocean's Eleven Disc 2", series: false));
    }
}

public class RipPathsTests
{
    private static readonly RipConfig Config = new() { TempRoot = @"C:\Video", DefaultInputDrive = "D:", DefaultOutputDrive = "F" };

    [Fact]
    public void Movie_Disc1()
    {
        var paths = RipPaths.Create(new RipOptions { Title = "The Matrix" }, Config);

        Assert.Equal("D:", paths.DriveLetter);
        Assert.Equal("F:", paths.OutputDriveLetter);
        Assert.Equal(@"C:\Video\The Matrix", paths.MakeMkvOutputDir);
        Assert.Equal(@"F:\DVDs\The Matrix", paths.FinalOutputDir);
        Assert.Equal(@"F:\DVDs\The Matrix\extras", paths.ExtrasDir);
    }

    [Fact]
    public void Bluray_GoesToTheBlurayFolder() =>
        Assert.Equal(@"F:\Bluray\The Matrix", RipPaths.Create(new RipOptions { Title = "The Matrix", Bluray = true }, Config).FinalOutputDir);

    [Fact]
    public void Movie_Disc2_UsesDiscSubfolder()
    {
        var paths = RipPaths.Create(new RipOptions { Title = "The Matrix", Disc = 2 }, Config);
        Assert.Equal(@"C:\Video\The Matrix\Disc2", paths.MakeMkvOutputDir);
    }

    [Fact]
    public void Series_WithSeason()
    {
        var paths = RipPaths.Create(new RipOptions { Title = "Fargo", Series = true, Season = 1 }, Config);
        Assert.Equal(@"F:\Series\Fargo\Season 1\Disc1", paths.FinalOutputDir);
    }

    [Theory]
    [InlineData(1, 1, @"C:\Video\Fargo\Season1\Disc1")]
    [InlineData(2, 3, @"C:\Video\Fargo\Season2\Disc3")]
    [InlineData(0, 1, @"C:\Video\Fargo\Disc1")]
    public void Series_EachDiscHasItsOwnWorkFolder(int season, int disc, string expected) =>
        Assert.Equal(expected, RipPaths.WorkFolder(new RipOptions { Title = "Fargo", Series = true, Season = season, Disc = disc }, Config));

    [Fact]
    public void Series_WithoutSeason()
    {
        var paths = RipPaths.Create(new RipOptions { Title = "Fargo", Series = true }, Config);
        Assert.Equal(@"F:\Series\Fargo\Disc1", paths.FinalOutputDir);
    }

    [Fact]
    public void Series_SpecialsSeason_GoesToSeason0()
    {
        var options = new RipOptions { Title = "Fargo", Series = true, Season = 0, SpecialsSeason = true };
        Assert.True(options.HasSeasonFolder);
        Assert.Equal(@"F:\Series\Fargo\Season 0", RipPaths.Create(options, Config).FinalOutputDir);
    }

    [Fact]
    public void SpecialsSeason_IsIgnoredForFilmsAndOtherSeasons()
    {
        Assert.False(new RipOptions { Title = "X", SpecialsSeason = true }.HasSeasonFolder);
        Assert.Equal(@"F:\DVDs\X", RipPaths.Create(new RipOptions { Title = "X", SpecialsSeason = true }, Config).FinalOutputDir);
        Assert.Equal(@"F:\Series\Fargo\Season 2\Disc1",
            RipPaths.Create(new RipOptions { Title = "Fargo", Series = true, Season = 2, SpecialsSeason = true }, Config).FinalOutputDir);
    }

    [Fact]
    public void QueueEntry_KeepsSpecialsSeason()
    {
        var json = System.Text.Json.JsonSerializer.Serialize(new QueueEntry { Title = "Fargo", Series = true, SpecialsSeason = true });
        Assert.True(System.Text.Json.JsonSerializer.Deserialize<QueueEntry>(json)!.SpecialsSeason);
    }

    [Fact]
    public void ExplicitDrives_OverrideConfigDefaults()
    {
        var paths = RipPaths.Create(new RipOptions { Title = "X", Drive = @"G:\", OutputDrive = "H" }, Config);

        Assert.Equal("G:", paths.DriveLetter);
        Assert.Equal(@"H:\DVDs\X", paths.FinalOutputDir);
    }
}

public class StepTrackerTests
{
    [Fact]
    public void RemainingSteps_ExcludeCompleted()
    {
        var tracker = new StepTracker();
        tracker.SetCurrentStep(1);
        tracker.CompleteCurrentStep();
        tracker.SetCurrentStep(2);

        Assert.Equal(new[] { 2, 3, 4 }, tracker.GetRemainingSteps().Select(s => s.Number));
        Assert.Single(tracker.CompletedSteps);
    }

    [Fact]
    public void CompletingTwice_DoesNotDuplicate()
    {
        var tracker = new StepTracker();
        tracker.SetCurrentStep(1);
        tracker.CompleteCurrentStep();
        tracker.CompleteCurrentStep();

        Assert.Single(tracker.CompletedSteps);
    }
}

public class FileHelperTests
{
    [Fact]
    public void GetUniqueFilePath_AddsCounterOnClash()
    {
        using var temp = new TempDir();
        File.WriteAllText(temp.Combine("a.mp4"), "");
        File.WriteAllText(temp.Combine("a-2.mp4"), "");

        Assert.Equal(temp.Combine("a-3.mp4"), FileHelper.GetUniqueFilePath(temp.Path, "a.mp4"));
        Assert.Equal(temp.Combine("b.mp4"), FileHelper.GetUniqueFilePath(temp.Path, "b.mp4"));
    }
}

public class RipConfigTests
{
    [Theory]
    [InlineData(@"app\HandBrakeCLI.exe")]
    [InlineData(@"local\Microsoft\WinGet\Links\HandBrakeCLI.exe")]
    [InlineData(@"local\Microsoft\WinGet\Packages\HandBrake.HandBrake.CLI_Microsoft.Winget.Source_8wekyb3d8bbwe\HandBrakeCLI.exe")]
    [InlineData(null)]
    public void FindHandBrake_BesideTheAppOrFromWinget(string? file)
    {
        using var temp = new TempDir();
        var expected = file == null ? null : temp.Combine(file);
        if (expected != null)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(expected)!);
            File.WriteAllText(expected, "");
        }
        Assert.Equal(expected, RipConfig.FindHandBrake(temp.Combine("app"), temp.Combine("local")));
    }

    [Fact]
    public void Parse_ReadsSampleShape()
    {
        var config = RipConfig.Parse("""
            {
              "makemkvPath": "C:\\Tools\\makemkvcon64.exe",
              "handbrakePath": "",
              "tempRoot": "D:\\Rips",
              "defaultInputDrive": "G:",
              "defaultOutputDrive": "F:",
              "driveLabels": { "0": "Internal", "1": "ASUS external" },
              "tmdbApiKey": "abc",
            }
            """);

        Assert.Equal(@"C:\Tools\makemkvcon64.exe", config.MakeMkvPath);
        Assert.Equal(@"D:\Rips", config.TempRoot);
        Assert.Equal(@"D:\Rips\logs", config.LogDirectory);
        Assert.Equal(@"D:\Rips\handbrake-queue.json", config.QueueFilePath);
        Assert.Equal("G:", config.DefaultInputDrive);
        Assert.Equal("F:", config.DefaultOutputDrive);
        Assert.Equal("ASUS external", config.GetDriveLabel(1));
        Assert.Equal("unknown drive", config.GetDriveLabel(5));
        Assert.Equal("abc", config.TmdbApiKey);
    }

    [Fact]
    public void Parse_BlankValuesFallBackToDefaults()
    {
        var config = RipConfig.Parse("""{ "tempRoot": "", "defaultInputDrive": "", "defaultOutputDrive": "" }""");

        Assert.Equal(@"C:\Video", config.TempRoot);
        Assert.Equal("D:", config.DefaultInputDrive);
        Assert.Equal("E:", config.DefaultOutputDrive);
    }

    [Fact]
    public void Load_FindsConfigInParentFolder()
    {
        using var temp = new TempDir();
        File.WriteAllText(temp.Combine(RipConfig.FileName), """{ "tempRoot": "Q:\\Rips" }""");
        var nested = Directory.CreateDirectory(temp.Combine("bin", "Debug")).FullName;

        var found = RipConfig.FindConfigFile(nested);
        var config = RipConfig.Load(found);

        Assert.Equal(temp.Combine(RipConfig.FileName), found);
        Assert.Equal(@"Q:\Rips", config.TempRoot);
        Assert.Equal(found, config.SourcePath);
    }

    [Fact]
    public void Load_MissingFile_UsesDefaultDriveLabels()
    {
        using var temp = new TempDir();
        var config = RipConfig.Load(temp.Combine("does-not-exist.json"));

        Assert.Null(config.SourcePath);
        Assert.Equal("Internal drive", config.GetDriveLabel(0));
    }
}

public class CommandLineParserTests
{
    [Fact]
    public void Parse_NormalizesDrives()
    {
        var options = CommandLineParser.Parse(new[] { "-title", "X", "-drive", @"g:\", "-outputDrive", "F::" });

        Assert.Equal("g:", options.Drive);
        Assert.Equal("F:", options.OutputDrive);
    }

    [Fact]
    public void Parse_DrivesDefaultToEmpty_SoConfigDecides()
    {
        var options = CommandLineParser.Parse(new[] { "-title", "X" });

        Assert.Equal("", options.Drive);
        Assert.Equal("", options.OutputDrive);
    }

    [Fact]
    public void Parse_QueueAndProcessQueue_AreExclusive()
    {
        Assert.Throws<ArgumentException>(() => CommandLineParser.Parse(new[] { "-title", "X", "-queue", "-processQueue" }));
    }

    [Fact]
    public void Parse_ProcessQueue_NeedsNoTitle()
    {
        Assert.True(CommandLineParser.Parse(new[] { "-processQueue" }).ProcessQueue);
    }

    [Fact]
    public void Parse_MissingTitle_Throws()
    {
        Assert.Throws<ArgumentException>(() => CommandLineParser.Parse(new[] { "-series" }));
    }
}

public class EncodeQualityTests
{
    [Theory]
    [InlineData(null, "Fast 1080p30")] // older settings and queued jobs
    [InlineData("nonsense", "Fast 1080p30")]
    [InlineData("HIGH", "HQ 1080p30 Surround")]
    [InlineData("highest", "Super HQ 1080p30 Surround")]
    public void Of_GivesHandBrakesPreset(string? key, string preset) => Assert.Equal(preset, EncodeQuality.Of(key).Preset);

    [Fact]
    public void Estimate_GoesByLogsOfTheSameQuality()
    {
        using var temp = new TempDir();
        for (var i = 0; i < 3; i++)
            File.WriteAllLines(temp.Combine($"{i}.log"), new[]
            {
                "[2026-12-01 21:00:00] STEP 1/4: Starting MakeMKV rip...", "[2026-12-01 21:30:00] STEP 1/4: MakeMKV rip complete - 1 file(s)",
                "[2026-12-01 21:30:00] HandBrake preset: HQ 1080p30 Surround", "[2026-12-01 21:30:00] STEP 2/4: Starting HandBrake encoding...",
                "[2026-12-01 23:00:00] STEP 2/4: HandBrake encoding complete"
            });
        Assert.Equal(3.0, RipTimeHistory.EncodeToRipRatio(temp.Path, bluray: false, quality: EncodeQuality.High));
        Assert.Equal(RipTimeHistory.DefaultDvdRatio, RipTimeHistory.EncodeToRipRatio(temp.Path, bluray: false));
        Assert.Equal(RipTimeHistory.DefaultDvdRatio * 4, RipTimeHistory.EncodeToRipRatio(temp.Path, bluray: false, quality: EncodeQuality.Highest));
    }
}

public class RipTimeHistoryTests
{
    private static string[] Log(string type, string ripStart, string ripEnd, string encStart, string encEnd) => new[]
    {
        $"[2026-12-21 21:44:54] Type: {type}",
        $"[2026-12-21 {ripStart}] STEP 1/4: Starting MakeMKV rip...",
        $"[2026-12-21 {ripEnd}] STEP 1/4: MakeMKV rip complete - 2 file(s)",
        $"[2026-12-21 {encStart}] STEP 2/4: Starting HandBrake encoding...",
        $"[2026-12-21 {encEnd}] STEP 2/4: HandBrake encoding complete - 2 file(s) encoded"
    };

    [Fact]
    public void Parse_EncodeOverRipTime()
    {
        var r = RipTimeHistory.Parse(Log("Movie", "21:00:00", "21:30:00", "21:30:10", "21:45:10"));
        Assert.Equal((0.5, false, "Fast 1080p30"), r);
    }

    [Fact]
    public void Parse_SpotsBluray_AndSkipsShortOrUnfinishedRips()
    {
        Assert.True(RipTimeHistory.Parse(Log("Blu-ray", "21:00:00", "21:30:00", "21:30:00", "23:30:00"))!.Value.Bluray);
        Assert.Null(RipTimeHistory.Parse(Log("Movie", "21:00:00", "21:02:00", "21:02:00", "21:05:00")));
        Assert.Null(RipTimeHistory.Parse(Log("Movie", "21:00:00", "21:30:00", "21:30:00", "21:45:00").Take(4)));
    }

    [Fact]
    public void EncodeToRipRatio_MedianOfMatchingLogs_ElseDefault()
    {
        var dir = Path.Combine(Path.GetTempPath(), "ripdisc-history-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            Assert.Equal(RipTimeHistory.DefaultBlurayRatio, RipTimeHistory.EncodeToRipRatio(dir, bluray: true));
            File.WriteAllLines(Path.Combine(dir, "a.log"), Log("Movie", "21:00:00", "21:30:00", "21:30:00", "21:45:00")); // 0.5
            File.WriteAllLines(Path.Combine(dir, "b.log"), Log("Movie", "21:00:00", "21:30:00", "21:30:00", "22:00:00")); // 1.0
            File.WriteAllLines(Path.Combine(dir, "c.log"), Log("Movie", "21:00:00", "21:30:00", "21:30:00", "22:30:00")); // 2.0
            File.WriteAllLines(Path.Combine(dir, "d.log"), Log("Blu-ray", "21:00:00", "21:30:00", "21:30:00", "23:30:00"));
            Assert.Equal(1.0, RipTimeHistory.EncodeToRipRatio(dir, bluray: false));
            Assert.Equal(RipTimeHistory.DefaultBlurayRatio, RipTimeHistory.EncodeToRipRatio(dir, bluray: true)); // only 1 Blu-ray log
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void ClockTime_SaysTomorrowPastMidnight()
    {
        var now = new DateTime(2026, 12, 22, 23, 30, 0);
        Assert.Equal("23:50", RipTimeHistory.ClockTime(now, TimeSpan.FromMinutes(20)));
        Assert.Equal("tomorrow 00:15", RipTimeHistory.ClockTime(now, TimeSpan.FromMinutes(45)));
    }
}

public class SaveSettingsTests
{
    [Fact]
    public void ChangesOnlyThatSetting_AndLoadsBack()
    {
        var dir = Path.Combine(Path.GetTempPath(), "ripdisc-cfg-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, RipConfig.FileName);
        try
        {
            File.WriteAllText(path, "{\n  \"tempRoot\": \"C:\\\\Video\",\n  \"DefaultOutputDrive\": \"E:\",\n  \"tmdbApiKey\": \"abc\",\n}");
            var config = RipConfig.Load(path);
            Assert.True(config.SaveSettings(("defaultOutputDrive", "F:")));

            var reloaded = RipConfig.Load(path);
            Assert.Equal("F:", reloaded.DefaultOutputDrive);
            Assert.Equal(@"C:\Video", reloaded.TempRoot);
            Assert.Equal("abc", reloaded.TmdbApiKey);
            Assert.Single(System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(path), "(?i)defaultoutputdrive"));
            Assert.False(File.Exists(path + ".saving"));
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void NoConfigYet_StartsOne_AndABrokenOneIsLeftAlone()
    {
        using var temp = new TempDir();
        var path = temp.Combine("RipTools", RipConfig.FileName);
        Assert.True(new RipConfig().SaveSettings(path, ("tempRoot", @"E:\Temp")));
        Assert.Equal(@"E:\Temp", RipConfig.Load(path).TempRoot);

        File.WriteAllText(path, "{ broken");
        Assert.False(new RipConfig().SaveSettings(path, ("tempRoot", "X")));
        Assert.Equal("{ broken", File.ReadAllText(path));
    }
}

public class RipAudioArgumentsTests
{
    [Fact]
    public void Defaults_OnlyDriveAndUnattended()
    {
        var args = RipAudioLauncher.BuildUnattendedArguments(@"C:\r\rip-audio.ps1", new RipAudioOptions { Drive = "d:" });
        Assert.Equal(@"-NoProfile -NonInteractive -ExecutionPolicy Bypass -File ""C:\r\rip-audio.ps1"" -Drive D -Unattended", args);
        Assert.DoesNotContain("EncodedCommand", args);
    }

    [Fact]
    public void EveryOption_IsPassed()
    {
        var args = RipAudioLauncher.BuildUnattendedArguments(@"C:\r\rip-audio.ps1", new RipAudioOptions
        {
            Drive = "G:", OutputDrive = "F:", Album = "Brothers in Arms", Artist = "Dire \"Straits\"", Format = "flac,mp3",
            Quality = 320, DiscNum = 2, ParanoiaLevel = 1, Retries = 20, RequireMusicBrainz = true, CheckEbayPrice = true, CoverArt = false
        });
        foreach (var part in new[] { "-Drive G", "-OutputDrive F", "-album \"Brothers in Arms\"", "-artist \"Dire 'Straits'\"", "-format \"flac,mp3\"",
                     "-Quality 320", "-Disc 2", "-ParanoiaLevel 1", "-Retries 20", "-RequireMusicBrainz", "-CheckEbayPrice", "-NoCoverArt", "-Unattended" })
            Assert.Contains(part, args);
    }

    [Fact]
    public void Queue_NeedsNoDrive()
    {
        var args = RipAudioLauncher.BuildUnattendedArguments("x.ps1", new RipAudioOptions { Drive = "D:", Album = "A", Queue = true });
        Assert.Contains("-Queue", args);
        Assert.DoesNotContain("-Drive", args);
    }

    [Fact]
    public void FindScript_PrefersTheConfiguredPath()
    {
        var dir = Path.Combine(Path.GetTempPath(), "ripaudio-find-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var script = Path.Combine(dir, RipAudioLauncher.ScriptName);
            File.WriteAllText(script, "param([switch]$Unattended, [switch]$Audiobook, [string]$OutputFolder, [string]$DiscInfo) $script:SetDisc = 0");
            Assert.Equal(script, RipAudioLauncher.FindScript(dir, @"C:\nowhere", null));
            Assert.Equal(script, RipAudioLauncher.FindScript(script, @"C:\nowhere", null));
            Assert.True(RipAudioLauncher.SupportsMusicTab(script));
            File.WriteAllText(script, "param([string]$Drive)");
            Assert.False(RipAudioLauncher.SupportsMusicTab(script));
        }
        finally { Directory.Delete(dir, true); }
    }
}
