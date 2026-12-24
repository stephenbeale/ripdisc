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

    private RipPipeline CreatePipeline(RipOptions options, string? finalDir = null)
    {
        var paths = new RipPaths
        {
            DriveLetter = "D:",
            OutputDriveLetter = "X:",
            MakeMkvOutputDir = _temp.Combine("Video", options.Title),
            FinalOutputDir = finalDir ?? _temp.Combine("Out", options.Title)
        };
        return new RipPipeline(options, _config, _ui, paths, _runner, _environment);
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
        Assert.Contains("The Matrix - DONE", _ui.Statuses);
        Assert.True(File.Exists(pipeline.LogFilePath));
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
        _runner.HandBrakeExitCode = args => args.Contains("--all-subtitles") ? 3 : 0;
        var pipeline = CreatePipeline(new RipOptions { Title = "Inception", Bluray = true });

        Assert.Equal(RipResult.Success, pipeline.Run());

        var handBrakeCalls = _runner.Calls.Where(c => c.FileName == "HandBrakeCLI.exe").ToList();
        Assert.Equal(2, handBrakeCalls.Count);
        Assert.DoesNotContain("--all-subtitles", handBrakeCalls[1].Arguments);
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

    // ----- A run only ever touches files it made itself -----

    private static Dictionary<string, string> Snapshot(string dir) =>
        Directory.GetFiles(dir, "*", SearchOption.AllDirectories).ToDictionary(f => f, File.ReadAllText);

    private static void AssertUntouched(Dictionary<string, string> before)
    {
        foreach (var (path, content) in before)
        {
            Assert.True(File.Exists(path), $"{path} was deleted, renamed or moved");
            Assert.Equal(content, File.ReadAllText(path));
        }
    }

    private string CreateLibrary(string title, params string[] files)
    {
        var dir = _temp.Combine("Out", title);
        foreach (var file in files)
        {
            var path = Path.Combine(dir, file);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, $"original {file}");
        }
        return dir;
    }

    [Theory]
    [InlineData(1, false, false)]
    [InlineData(1, false, true)]
    [InlineData(2, false, false)]
    [InlineData(1, true, false)]
    public void ExistingLibraryFiles_AreNeverChanged(int disc, bool series, bool bluray)
    {
        var final = CreateLibrary("Scarface", "folder.jpg", "backdrop.PNG", "movie.nfo", "Scarface.en.srt",
            "title_t00.mp4", "title_t01.mp4", "Home video.mp4", "Scarface-Feature.mp4", "Scarface-Feature-BluRay.mp4",
            "Scarface-title_t00.mp4", Path.Combine("extras", "Scarface-title_t00.mp4"), Path.Combine("extras", "Trailer.mp4"));
        var before = Snapshot(final);
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _runner.MkvFiles["title_t01.mkv"] = 5;
        _runner.HandBrakeExitCode = args => bluray && args.Contains("--all-subtitles") ? 3 : 0;
        _ui.ConfirmAnswers.Enqueue(true); // start the rip
        _ui.ConfirmAnswers.Enqueue(true); // add it beside the existing film
        var pipeline = CreatePipeline(new RipOptions { Title = "Scarface", Disc = disc, Series = series, Bluray = bluray });

        Assert.Equal(RipResult.Success, pipeline.Run());

        AssertUntouched(before);
        Assert.Equal(before.Count + 2, Directory.GetFiles(final, "*", SearchOption.AllDirectories).Length);
    }

    [Fact]
    public void ExistingFilm_AsksBeforeRipping_AndDefaultsToNo()
    {
        var before = Snapshot(CreateLibrary("Scarface", "Scarface-Feature.mp4"));
        _ui.ConfirmAnswers.Enqueue(true); // start the rip; the folder question gets its default

        Assert.Equal(RipResult.Cancelled, CreatePipeline(new RipOptions { Title = "Scarface" }).Run());

        Assert.Equal(2, _ui.ConfirmPrompts.Count);
        Assert.Empty(_runner.Calls);
        AssertUntouched(before);
    }

    [Fact]
    public void FolderWithOnlyArtwork_DoesNotAsk()
    {
        CreateLibrary("Scarface", "folder.jpg");
        _runner.MkvFiles["title_t00.mkv"] = 1;

        Assert.Equal(RipResult.Success, CreatePipeline(new RipOptions { Title = "Scarface" }).Run());

        Assert.Single(_ui.ConfirmPrompts);
    }

    [Fact]
    public void BlurayBesideDvd_GetsItsOwnFeatureName()
    {
        var final = CreateLibrary("Scarface", "Scarface-Feature.mp4");
        _runner.MkvFiles["title_t00.mkv"] = 5;
        _ui.ConfirmAnswers.Enqueue(true);
        _ui.ConfirmAnswers.Enqueue(true);

        Assert.Equal(RipResult.Success, CreatePipeline(new RipOptions { Title = "Scarface", Bluray = true }).Run());

        Assert.Equal(5, new FileInfo(Path.Combine(final, "Scarface-Feature-BluRay.mp4")).Length);
    }

    [Fact]
    public void Disc1Finishing_LeavesDisc2sRipAlone()
    {
        // Disc 2 rips into a subfolder of Disc 1's temp folder
        var disc2 = _temp.Combine("Video", "Scarface", "Disc2");
        Directory.CreateDirectory(disc2);
        File.WriteAllText(Path.Combine(disc2, "title_t00.mkv"), "still being ripped");
        var before = Snapshot(disc2);
        _runner.MkvFiles["title_t00.mkv"] = 4;

        Assert.Equal(RipResult.Success, CreatePipeline(new RipOptions { Title = "Scarface" }).Run());

        AssertUntouched(before);
        Assert.False(File.Exists(_temp.Combine("Video", "Scarface", "title_t00.mkv")));
    }

    [Fact]
    public void FailedEncode_KeepsMkvsAndExistingFiles_AndLeavesNoPartialFile()
    {
        var final = CreateLibrary("Scarface", "title_t00.mp4");
        var before = Snapshot(final);
        _runner.MkvFiles["title_t00.mkv"] = 4;
        _runner.HandBrakeExitCode = _ => 3;
        _ui.ConfirmAnswers.Enqueue(true);
        _ui.ConfirmAnswers.Enqueue(true);

        Assert.Equal(RipResult.Failed, CreatePipeline(new RipOptions { Title = "Scarface", Bluray = true }).Run());

        AssertUntouched(before);
        Assert.Single(Directory.GetFiles(final));
        Assert.True(File.Exists(_temp.Combine("Video", "Scarface", "title_t00.mkv")));
    }

    [Fact]
    public void EmptyEncode_IsAFailure_AndKeepsTheMkv()
    {
        _runner.MkvFiles["title_t00.mkv"] = 0; // the fake encode copies the size

        Assert.Equal(RipResult.Failed, CreatePipeline(new RipOptions { Title = "Scarface" }).Run());

        Assert.True(File.Exists(_temp.Combine("Video", "Scarface", "title_t00.mkv")));
    }

    [Fact]
    public void ReservedNames_AreNeverHandedOutTwice()
    {
        var dir = _temp.Combine("reserve");
        Directory.CreateDirectory(dir);
        var paths = new System.Collections.Concurrent.ConcurrentBag<string>();

        Parallel.For(0, 40, _ => paths.Add(FileHelper.ReserveUniqueFilePath(dir, "title_t00.mp4")));

        Assert.Equal(40, paths.Distinct().Count());
    }
}
