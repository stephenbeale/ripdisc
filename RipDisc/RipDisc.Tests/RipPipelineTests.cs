using RipDisc.Core;

namespace RipDisc.Tests;

/// <summary>
/// Runs the real pipeline end to end against fake MakeMKV/HandBrake and a temp folder -
/// no drive, no tools, nothing ejected or opened.
/// </summary>
public sealed class RipPipelineTests : IDisposable
{
    private const long GB = 1024L * 1024 * 1024;

    private readonly TempDir _temp = new();
    private readonly FakeRipUI _ui = new();
    private readonly FakeProcessRunner _runner = new();
    private readonly FakeRipEnvironment _environment = new();
    private readonly RipConfig _config;

    public RipPipelineTests()
    {
        _config = new RipConfig
        {
            TempRoot = _temp.Combine("Video"),
            MakeMkvPath = "makemkvcon64.exe",
            HandBrakePath = "HandBrakeCLI.exe"
        };
    }

    public void Dispose() => _temp.Dispose();

    private RipPipeline CreatePipeline(RipOptions options, string? finalDir = null, Action? discFinished = null, long largestDvdTitle = 8_500_000_000)
    {
        var paths = new RipPaths
        {
            DriveLetter = "D:",
            OutputDriveLetter = "X:",
            MakeMkvOutputDir = _temp.Combine("Video", options.Title),
            FinalOutputDir = finalDir ?? _temp.Combine("Out", options.Title),
            ExtrasFolderName = LibraryNaming.ExtrasFolder(_config.PlexStyle)
        };
        return new RipPipeline(options, _config, _ui, paths, _runner, _environment) { DiscFinished = discFinished, LargestDvdTitle = largestDvdTitle };
    }

    [Fact]
    public void Bluray_FullRun_TagsFeatureAsBluRay()
    {
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix", Bluray = true });

        var result = pipeline.Run();

        Assert.Equal(RipResult.Success, result);
        var final = _temp.Combine("Out", "The Matrix");
        Assert.Equal(5, new FileInfo(Path.Combine(final, "The Matrix-Feature-BluRay.mp4")).Length);
        Assert.False(File.Exists(Path.Combine(final, "The Matrix-Feature.mp4")));
        Assert.True(File.Exists(Path.Combine(final, "extras", "The Matrix-title_t00.mp4")));
    }

    [Fact]
    public void PlexStyle_FullRun_NamesFilmAfterFolder_ExtrasInOther()
    {
        _config.LibraryStyle = "plex";
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var final = _temp.Combine("Out", "The Matrix (1999)");
        var result = CreatePipeline(new RipOptions { Title = "The Matrix", Year = "1999" }, final).Run();

        Assert.Equal(RipResult.Success, result);
        Assert.Equal(5, new FileInfo(Path.Combine(final, "The Matrix (1999).mp4")).Length);
        Assert.True(File.Exists(Path.Combine(final, "Other", "The Matrix (1999)-title_t00.mp4")));
        Assert.False(Directory.Exists(Path.Combine(final, "extras")));
    }

    [Fact]
    public void PlexStyle_Bluray_BesideDvd_KeepsBoth()
    {
        _config.LibraryStyle = "plex";
        var final = _temp.Combine("Out", "The Matrix (1999)");
        Directory.CreateDirectory(final);
        File.WriteAllText(Path.Combine(final, "The Matrix (1999).mp4"), "dvd");
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var result = CreatePipeline(new RipOptions { Title = "The Matrix", Year = "1999", Bluray = true }, final).Run();

        Assert.Equal(RipResult.Success, result);
        Assert.Equal(5, new FileInfo(Path.Combine(final, "The Matrix (1999) - BluRay.mp4")).Length);
        Assert.Equal("dvd", File.ReadAllText(Path.Combine(final, "The Matrix (1999).mp4")));
        Assert.False(File.Exists(Path.Combine(final, "Other", "The Matrix (1999).mp4")));
    }

    [Fact]
    public void JellyfinStyle_Bluray_BesideDvd_KeepsBoth()
    {
        var final = _temp.Combine("Out", "The Matrix");
        Directory.CreateDirectory(final);
        File.WriteAllText(Path.Combine(final, "The Matrix-Feature.mp4"), "dvd");
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var result = CreatePipeline(new RipOptions { Title = "The Matrix", Bluray = true }, final).Run();

        Assert.Equal(RipResult.Success, result);
        Assert.Equal(5, new FileInfo(Path.Combine(final, "The Matrix-Feature-BluRay.mp4")).Length);
        Assert.Equal("dvd", File.ReadAllText(Path.Combine(final, "The Matrix-Feature.mp4")));
    }

    [Fact]
    public void Movie_FullRun_RenamesFeatureAndMovesExtras()
    {
        _runner.MkvFiles["title_t00.mkv"] = 1;  // small extra
        _runner.MkvFiles["title_t01.mkv"] = 5;  // the feature
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" });

        var result = pipeline.Run();

        Assert.Equal(RipResult.Success, result);
        var final = _temp.Combine("Out", "The Matrix");
        Assert.True(File.Exists(Path.Combine(final, "The Matrix-Feature.mp4")));
        Assert.Equal(5, new FileInfo(Path.Combine(final, "The Matrix-Feature.mp4")).Length);
        Assert.True(File.Exists(Path.Combine(final, "extras", "The Matrix-title_t00.mp4")));
        Assert.False(Directory.Exists(_temp.Combine("Video", "The Matrix")), "temp MKV folder should be removed");
        Assert.Equal(new[] { "D:" }, _environment.Ejected);
        Assert.Equal(new[] { final }, _environment.Opened);
        Assert.Equal(final, pipeline.FolderToOpen);
        Assert.Contains("The Matrix - DONE", _ui.Statuses);
        Assert.True(File.Exists(pipeline.LogFilePath));
    }

    [Fact]
    public void OpenFolderOff_ReportsTheFolderWithoutOpeningIt()
    {
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix", OpenFolderWhenDone = false });

        Assert.Equal(RipResult.Success, pipeline.Run());

        Assert.Empty(_environment.Opened);
        Assert.Equal(_temp.Combine("Out", "The Matrix"), pipeline.FolderToOpen);
    }

    [Fact]
    public void OpenFolderOff_FailedEncode_ReportsTheLeftoversWithoutOpeningThem()
    {
        _runner.MkvFiles["title_t01.mkv"] = 5;
        _runner.HandBrakeExitCode = _ => 1;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix", OpenFolderWhenDone = false });

        Assert.Equal(RipResult.Failed, pipeline.Run());

        Assert.Empty(_environment.Opened);
        Assert.True(Directory.Exists(pipeline.FolderToOpen));
    }

    [Fact]
    public void DiscFinished_ComesAfterTheEjectAndBeforeTheEncode()
    {
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var seen = new List<(int Ejected, int Calls)>();
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" }, discFinished: () => seen.Add((_environment.Ejected.Count, _runner.Calls.Count)));

        Assert.Equal(RipResult.Success, pipeline.Run());

        Assert.Equal(new[] { (1, 1) }, seen); // ejected, and only MakeMKV has run
        Assert.Equal(2, _runner.Calls.Count);
    }

    // Little Big Man, 2026-12-21: the Blu-ray box was ticked and every subtitle was burned in
    [Theory]
    [InlineData(true, 5, true)]
    [InlineData(false, 101, true)] // box not ticked, too big for a DVD
    [InlineData(false, 5, false)]
    public void BlurayNeverSelectsAllSubtitles(bool ticked, long size, bool blurayMode)
    {
        _runner.MkvFiles["title_t01.mkv"] = size;
        var pipeline = CreatePipeline(new RipOptions { Title = "Little Big Man", Bluray = ticked }, largestDvdTitle: 100);

        Assert.Equal(RipResult.Success, pipeline.Run());

        var encode = _runner.Calls[1].Arguments;
        Assert.Equal(blurayMode, encode.Contains("--subtitle scan --subtitle-burned "));
        Assert.Equal(!blurayMode, encode.Contains("--all-subtitles --subtitle-burned=none"));
    }

    [Fact]
    public void QueuedRip_HasNoFolderToOpen()
    {
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix", Queue = true });

        Assert.Equal(RipResult.Success, pipeline.Run());

        Assert.Null(pipeline.FolderToOpen);
    }

    [Fact]
    public void Series_FullRun_PrefixesWithTitle()
    {
        _runner.MkvFiles["title_t00.mkv"] = 2;
        _runner.MkvFiles["title_t01.mkv"] = 2;
        var pipeline = CreatePipeline(new RipOptions { Title = "Fargo", Series = true, Season = 1 });

        Assert.Equal(RipResult.Success, pipeline.Run());

        var final = _temp.Combine("Out", "Fargo");
        Assert.True(File.Exists(Path.Combine(final, "Fargo-title_t00.mp4")));
        Assert.True(File.Exists(Path.Combine(final, "Fargo-title_t01.mp4")));
    }

    [Fact]
    public void DecliningStart_RunsNothing()
    {
        _ui.ConfirmAnswers.Enqueue(false);
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" });

        var result = pipeline.Run();

        Assert.Equal(RipResult.Cancelled, result);
        Assert.Empty(_runner.Calls);
        Assert.Empty(_environment.Ejected);
    }

    [Fact]
    public void MisplacedSeriesMetadata_AsksFirst_AndDefaultsToNo()
    {
        // No queued answer, so the fake returns the prompt's default
        var pipeline = CreatePipeline(new RipOptions { Title = "Fargo Season 1", Series = true });

        var result = pipeline.Run();

        Assert.Equal(RipResult.Cancelled, result);
        Assert.Equal(new[] { "Continue with this title?" }, _ui.ConfirmPrompts);
        Assert.Empty(_runner.Calls);
    }

    [Fact]
    public void ExistingMkvFolder_ChooseSuffixed_RipsIntoNewFolder()
    {
        var existing = _temp.Combine("Video", "The Matrix");
        Directory.CreateDirectory(existing);
        File.WriteAllText(Path.Combine(existing, "old.mkv"), "keep me");
        _ui.ChooseAnswers.Enqueue(1);
        _runner.MkvFiles["title_t00.mkv"] = 3;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix", Queue = true });

        Assert.Equal(RipResult.Success, pipeline.Run());

        Assert.Equal("keep me", File.ReadAllText(Path.Combine(existing, "old.mkv")));
        Assert.Equal(existing + "-1", pipeline.MakeMkvOutputDir);
        Assert.Contains(_runner.Calls, c => c.Arguments.Contains(existing + "-1"));
    }

    [Fact]
    public void ExistingMkvFolder_CancelledChoice_LeavesFilesAndRunsNothing()
    {
        var existing = _temp.Combine("Video", "The Matrix");
        Directory.CreateDirectory(existing);
        File.WriteAllText(Path.Combine(existing, "old.mkv"), "keep me");
        _ui.ChooseAnswers.Enqueue(-1);
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" });

        Assert.Equal(RipResult.Cancelled, pipeline.Run());

        Assert.True(File.Exists(Path.Combine(existing, "old.mkv")));
        Assert.Empty(_runner.Calls);
    }

    [Fact]
    public void MakeMkvFailure_ReportsAnalysedMessage_AndDoesNotEject()
    {
        _runner.MakeMkvExitCode = 1;
        _runner.MakeMkvOutput = "Error 'OS error - STATUS_DEVICE_NOT_CONNECTED' occurred";
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" });

        Assert.Equal(RipResult.Failed, pipeline.Run());

        Assert.True(_ui.Wrote("Message: The drive disconnected"));
        Assert.Empty(_environment.Ejected);
        Assert.Contains("The Matrix - ERROR", _ui.Statuses);
    }

    [Fact]
    public void Bluray_SubtitleFailure_RetriesWithoutSubtitles()
    {
        _runner.MkvFiles["title_t00.mkv"] = 4;
        _runner.HandBrakeExitCode = args => args.Contains("--subtitle scan") ? 3 : 0;
        var pipeline = CreatePipeline(new RipOptions { Title = "Inception", Bluray = true });

        Assert.Equal(RipResult.Success, pipeline.Run());

        var handBrakeCalls = _runner.Calls.Where(c => c.FileName == "HandBrakeCLI.exe").ToList();
        Assert.Equal(2, handBrakeCalls.Count);
        Assert.Contains("--subtitle none", handBrakeCalls[1].Arguments);
    }

    [Fact]
    public void OutputDriveNotReady_FailsAtEncodeStep_KeepingMkvs()
    {
        _runner.MkvFiles["title_t00.mkv"] = 4;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" });
        _environment.DriveReady = false;

        Assert.Equal(RipResult.Failed, pipeline.Run());

        Assert.True(_ui.Wrote("Error at: STEP 2/4: HandBrake encoding"));
        Assert.True(File.Exists(_temp.Combine("Video", "The Matrix", "title_t00.mkv")));
    }

    [Fact]
    public void Cancellation_StopsWithCancelledResult()
    {
        _runner.MkvFiles["title_t00.mkv"] = 4;
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" });

        Assert.Equal(RipResult.Cancelled, pipeline.Run(cts.Token));
        Assert.Empty(_environment.Ejected);
    }

    [Fact]
    public void QueueMode_WritesQueueEntry_AndSkipsEncoding()
    {
        _runner.MkvFiles["title_t00.mkv"] = 4;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix", Disc = 1, Queue = true });

        Assert.Equal(RipResult.Success, pipeline.Run());

        var queue = new RipQueue(_config.QueueFilePath).Read();
        var entry = Assert.Single(queue);
        Assert.Equal("The Matrix", entry.Title);
        Assert.Equal(pipeline.MakeMkvOutputDir, entry.MakeMkvOutputDir);
        Assert.DoesNotContain(_runner.Calls, c => c.FileName == "HandBrakeCLI.exe");
    }
}
