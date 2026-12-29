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

    private RipPipeline CreatePipeline(RipOptions options, string? finalDir = null, Action<bool>? discFinished = null)
    {
        var paths = new RipPaths
        {
            DriveLetter = "D:",
            OutputDriveLetter = "X:",
            MakeMkvOutputDir = _temp.Combine("Video", options.Title),
            FinalOutputDir = finalDir ?? _temp.Combine("Out", options.Title),
            ExtrasFolderName = LibraryNaming.ExtrasFolder(_config.PlexStyle)
        };
        return new RipPipeline(options, _config, _ui, paths, _runner, _environment) { DiscFinished = discFinished };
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
        Assert.True(File.Exists(Path.Combine(final, "extras", "The Matrix-Extra01.mp4")));
        Assert.Equal(new RipSummary { Rips = 1, Files = 2, Bytes = 6 }, pipeline.Summary);
    }

    [Fact]
    public void Summary_CountsOnlyWhatThisRipMade()
    {
        var final = _temp.Combine("Out", "Show", "Season 1", "Disc1");
        Directory.CreateDirectory(final);
        File.WriteAllBytes(Path.Combine(final, "Home video.mp4"), new byte[100]);
        _runner.MkvFiles["title_t00.mkv"] = 3;
        _ui.ChooseAnswers.Enqueue(0); // keep both
        _ui.ConfirmAnswers.Enqueue(true);
        _ui.ConfirmAnswers.Enqueue(true);
        var pipeline = CreatePipeline(new RipOptions { Title = "Show", Series = true, Season = 1 }, final);

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Equal((1, 3L), (pipeline.Summary.Files, pipeline.Summary.Bytes));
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
        Assert.True(File.Exists(Path.Combine(final, "Other", "The Matrix (1999)-Extra01.mp4")));
        Assert.False(Directory.Exists(Path.Combine(final, "extras")));
    }

    [Fact]
    public void PlexStyle_Bluray_BesideDvd_KeepsBoth()
    {
        _ui.ConfirmAnswers.Enqueue(true); // start the rip
        _ui.ChooseAnswers.Enqueue(0); // keep both, beside the DVD version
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
        _ui.ConfirmAnswers.Enqueue(true); // start the rip
        _ui.ChooseAnswers.Enqueue(0); // keep both, beside the DVD version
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
        Assert.True(File.Exists(Path.Combine(final, "extras", "The Matrix-Extra01.mp4")));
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DiscFinished_SaysWhetherTheDiscCameOut(bool stuck)
    {
        _runner.MkvFiles["title_t01.mkv"] = 5;
        _environment.DiscStuck = stuck;
        bool? isOut = null;
        Assert.Equal(RipResult.Success, CreatePipeline(new RipOptions { Title = "The Matrix" }, discFinished: o => isOut = o).Run());
        Assert.Equal(!stuck, isOut);
    }

    [Fact]
    public void DiscFinished_ComesAfterTheEjectAndBeforeTheEncode()
    {
        _runner.MkvFiles["title_t01.mkv"] = 5;
        var seen = new List<(int Ejected, int Calls)>();
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix" }, discFinished: _ => seen.Add((_environment.Ejected.Count, _runner.Calls.Count)));

        Assert.Equal(RipResult.Success, pipeline.Run());

        Assert.Equal(new[] { (1, 1) }, seen); // ejected, and only MakeMKV has run
        Assert.Equal(2, _runner.Calls.Count);
    }

    // Little Big Man, 2026-12-21: the Blu-ray box was ticked and every subtitle was burned in
    [Theory]
    [InlineData(true, 5, true)]
    [InlineData(false, 101, true)] // box not ticked, too big for a DVD: asks, Yes by default
    [InlineData(false, 5, false)]
    public void BlurayNeverSelectsAllSubtitles(bool ticked, long size, bool blurayMode)
    {
        _runner.MkvFiles["title_t01.mkv"] = size;
        var pipeline = CreatePipeline(new RipOptions { Title = "Little Big Man", Bluray = ticked });
        pipeline.DvdTitleLimitBytes = 100;

        Assert.Equal(RipResult.Success, pipeline.Run());

        var encode = _runner.Calls[1].Arguments;
        Assert.Equal(blurayMode, encode.Contains("--subtitle scan --subtitle-burned "));
        Assert.Equal(!blurayMode, encode.Contains("--all-subtitles --subtitle-burned=none"));
    }

    [Theory]
    [InlineData(1, false)]
    [InlineData(2, false)]
    [InlineData(1, true)]
    public void UntickedBluray_GoesToTheBlurayFolder(int disc, bool saysNo)
    {
        _runner.MkvFiles["title_t01.mkv"] = 101;
        if (saysNo)
        {
            _ui.ConfirmAnswers.Enqueue(true);  // start the rip
            _ui.ConfirmAnswers.Enqueue(false); // not a Blu-ray
        }
        var pipeline = CreatePipeline(new RipOptions { Title = "Little Big Man", Disc = disc }, _temp.Combine("Out", "DVDs", "Little Big Man"));
        pipeline.DvdTitleLimitBytes = 100;

        Assert.Equal(RipResult.Success, pipeline.Run());

        var expected = _temp.Combine("Out", saysNo ? "DVDs" : "Bluray", "Little Big Man");
        var other = _temp.Combine("Out", saysNo ? "Bluray" : "DVDs", "Little Big Man");
        Assert.Equal(expected, pipeline.FinalOutputDir);
        Assert.Single(Directory.GetFiles(expected, "*.mp4", SearchOption.AllDirectories));
        Assert.False(Directory.Exists(other), "no empty folder left in the other library");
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
        _ui.ChooseAnswers.Enqueue(0);
        _runner.MkvFiles["title_t00.mkv"] = 3;
        var pipeline = CreatePipeline(new RipOptions { Title = "The Matrix", Queue = true });

        Assert.Equal(RipResult.Success, pipeline.Run());

        Assert.Equal("keep me", File.ReadAllText(Path.Combine(existing, "old.mkv")));
        Assert.Equal(existing + "-2", pipeline.MakeMkvOutputDir);
        Assert.Contains(_runner.Calls, c => c.Arguments.Contains(existing + "-2"));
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
        Assert.Contains("--subtitle scan --subtitle-burned", handBrakeCalls[0].Arguments);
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
        _runner.HandBrakeExitCode = args => bluray && args.Contains("--subtitle scan") ? 3 : 0;
        _ui.ConfirmAnswers.Enqueue(true); // start the rip
        _ui.ChooseAnswers.Enqueue(series ? 1 : 0); // keep both, beside the existing film
        var pipeline = CreatePipeline(new RipOptions { Title = "Scarface", Disc = disc, Series = series, Bluray = bluray });

        Assert.Equal(RipResult.Success, pipeline.Run());

        AssertUntouched(before);
        Assert.Equal(before.Count + 2, Directory.GetFiles(final, "*", SearchOption.AllDirectories).Length);
    }

    [Fact]
    public void ExistingFilm_Cancelled_RipsNothing()
    {
        var before = Snapshot(CreateLibrary("Scarface", "Scarface-Feature.mp4"));

        Assert.Equal(RipResult.Cancelled, CreatePipeline(new RipOptions { Title = "Scarface" }).Run());

        Assert.Contains("Scarface-Feature.mp4", Assert.Single(_ui.ChoosePrompts));
        Assert.Empty(_runner.Calls);
        AssertUntouched(before);
    }

    [Fact]
    public void ExistingFilm_KeepBoth_SavesUnderTheNameShown()
    {
        var final = CreateLibrary("Scarface", "Scarface-Feature.mp4");
        var before = Snapshot(final);
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _ui.ChooseAnswers.Enqueue(0);

        Assert.Equal(RipResult.Success, CreatePipeline(new RipOptions { Title = "Scarface" }).Run());

        Assert.Contains("Scarface-Feature-2.mp4", _ui.ChooseOptions[0][0]);
        Assert.True(File.Exists(Path.Combine(final, "Scarface-Feature-2.mp4")));
        AssertUntouched(before);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExistingFilm_SeparateFolder(bool queue)
    {
        var before = Snapshot(CreateLibrary("Scarface", "Scarface-Feature.mp4"));
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _runner.MkvFiles["title_t01.mkv"] = 5;
        _ui.ChooseAnswers.Enqueue(1);

        Assert.Equal(RipResult.Success, CreatePipeline(new RipOptions { Title = "Scarface", Queue = queue }).Run());
        if (queue)
            Assert.Equal(RipResult.Success, new QueueProcessor(_config, _ui, (o, _) => CreatePipeline(o)).ProcessAll());

        var own = _temp.Combine("Out", "Scarface-2");
        Assert.True(File.Exists(Path.Combine(own, "Scarface-2-Feature.mp4")));
        Assert.True(File.Exists(Path.Combine(own, "extras", "Scarface-2-Extra01.mp4")));
        AssertUntouched(before);
        Assert.Equal(before.Count, Directory.GetFiles(_temp.Combine("Out", "Scarface"), "*", SearchOption.AllDirectories).Length);
    }

    [Theory]
    [InlineData(0, "Disc3")]
    [InlineData(1, "Disc1")]
    [InlineData(-1, null)]
    public void ExistingEpisodes_AskWhichDisc(int answer, string? savedIn)
    {
        var show = _temp.Combine("Out", "Extras");
        foreach (var disc in new[] { "Disc1", "Disc2" })
        {
            Directory.CreateDirectory(Path.Combine(show, disc));
            File.WriteAllText(Path.Combine(show, disc, "Extras-title_t00.mp4"), "original");
        }
        var before = Snapshot(show);
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _ui.ChooseAnswers.Enqueue(answer);

        var result = CreatePipeline(new RipOptions { Title = "Extras", Series = true }, Path.Combine(show, "Disc1")).Run();

        Assert.Equal(savedIn == null ? RipResult.Cancelled : RipResult.Success, result);
        AssertUntouched(before);
        var added = Directory.GetFiles(show, "*", SearchOption.AllDirectories).Except(before.Keys).ToList();
        Assert.Equal(savedIn, added.Count == 0 ? null : Path.GetFileName(Path.GetDirectoryName(Assert.Single(added))));
    }

    [Fact]
    public void NextFreeDisc_SkipsOneAnotherTabIsRipping()
    {
        var show = _temp.Combine("Out", "Extras");
        Directory.CreateDirectory(Path.Combine(show, "Disc1"));
        File.WriteAllText(Path.Combine(show, "Disc1", "a.mp4"), "original");
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _ui.ChooseAnswers.Enqueue(0);
        string? told = null;
        var options = new RipOptions { Title = "Extras", Series = true };
        var paths = new RipPaths { DriveLetter = "D:", OutputDriveLetter = "X:", MakeMkvOutputDir = _temp.Combine("Video", "Extras"), FinalOutputDir = Path.Combine(show, "Disc1") };
        var pipeline = new RipPipeline(options, _config, _ui, paths, _runner, _environment)
        {
            FolderInUse = f => f.EndsWith("Disc2"),
            FinalFolderChanged = f => told = f
        };

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Equal(Path.Combine(show, "Disc3"), told);
        Assert.Single(Directory.GetFiles(told!));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ExistingMkvFolder_DeletingNeedsASecondYes(bool sure)
    {
        var existing = _temp.Combine("Video", "The Matrix");
        Directory.CreateDirectory(existing);
        var old = Path.Combine(existing, "old.mkv");
        File.WriteAllText(old, "keep me");
        _runner.MkvFiles["title_t00.mkv"] = 1;
        _ui.ConfirmAnswers.Enqueue(true); // start the rip
        if (sure)
            _ui.ConfirmAnswers.Enqueue(true);
        _ui.ChooseAnswers.Enqueue(1); // delete; without the second yes the question comes back, and is cancelled

        var result = CreatePipeline(new RipOptions { Title = "The Matrix", Queue = true }).Run();

        Assert.Equal(sure ? RipResult.Success : RipResult.Cancelled, result);
        Assert.Equal(!sure, File.Exists(old));
        Assert.Equal(sure ? 1 : 2, _ui.ChoosePrompts.Count);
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
        _ui.ChooseAnswers.Enqueue(0); // keep both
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
        _ui.ChooseAnswers.Enqueue(0); // keep both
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

        var pipeline = CreatePipeline(new RipOptions { Title = "Scarface" });
        Assert.Equal(RipResult.Failed, pipeline.Run());

        Assert.True(File.Exists(_temp.Combine("Video", "Scarface", "title_t00.mkv")));
        Assert.Equal(0, pipeline.Summary.Rips);
        Assert.False(string.IsNullOrWhiteSpace(pipeline.Summary.Problem));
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

    private const string WinstanleyProbe =
        "{\"streams\":[{\"index\":2,\"codec_name\":\"hdmv_pgs_subtitle\",\"tags\":{\"language\":\"eng\"},\"disposition\":{\"forced\":0}}," +
        "{\"index\":3,\"codec_name\":\"hdmv_pgs_subtitle\",\"tags\":{\"language\":\"fra\"},\"disposition\":{\"forced\":0}}," +
        "{\"index\":4,\"codec_name\":\"hdmv_pgs_subtitle\",\"tags\":{\"language\":\"eng\"},\"disposition\":{\"forced\":1}}]}";

    [Fact]
    public void Bluray_EncodesWithForcedSubtitlesOnly_AndSavesTheFilmsTracks()
    {
        _config.FfmpegPath = "ffmpeg.exe";
        _config.FfprobePath = "ffprobe.exe";
        _runner.FfprobeJson = WinstanleyProbe;
        _runner.MkvFiles["title_t00.mkv"] = 9;  // the film
        _runner.MkvFiles["title_t01.mkv"] = 2;
        var pipeline = CreatePipeline(new RipOptions { Title = "Winstanley (1975)", Bluray = true });

        Assert.Equal(RipResult.Success, pipeline.Run());

        var final = _temp.Combine("Out", "Winstanley (1975)");
        Assert.All(_runner.Calls.Where(c => c.FileName == "HandBrakeCLI.exe"), c =>
        {
            Assert.Contains("--subtitle scan --subtitle-burned", c.Arguments);
            Assert.DoesNotContain("--all-subtitles", c.Arguments);
        });
        Assert.True(File.Exists(Path.Combine(final, "Winstanley (1975)-Feature-BluRay.mp4")));
        Assert.True(File.Exists(Path.Combine(final, "Winstanley (1975)-Feature-BluRay.eng.sup")), "English track follows the film's name");
        Assert.True(File.Exists(Path.Combine(final, "Winstanley (1975)-Feature-BluRay.eng.forced.sup")), "forced track kept too");
        Assert.Empty(Directory.GetFiles(final, "*.fra.sup", SearchOption.AllDirectories));
        Assert.Empty(Directory.GetFiles(Path.Combine(final, "extras"), "*.sup"));
        Assert.True(File.Exists(Path.Combine(final, "extras", "Winstanley (1975)-Extra01.mp4")));
        var ffmpeg = _runner.Calls.Single(c => c.FileName == "ffmpeg.exe");
        Assert.Contains("-n ", ffmpeg.Arguments);
        Assert.Contains("title_t00.mkv", ffmpeg.Arguments);
        // Saved before the MKVs were deleted
        var order = _runner.Calls.Select(c => c.FileName).ToList();
        Assert.True(order.IndexOf("ffmpeg.exe") > order.LastIndexOf("HandBrakeCLI.exe"));
        Assert.True(_ui.Wrote("--- SUBTITLES ---"));
        Assert.True(_ui.Wrote("opensubtitles.org"));
    }

    [Fact]
    public void Bluray_WithoutFfmpeg_StillFinishes_AndSaysWhy()
    {
        _config.FfmpegPath = "";
        _config.FfprobePath = "";
        _runner.MkvFiles["title_t00.mkv"] = 9;
        var pipeline = CreatePipeline(new RipOptions { Title = "Heat", Bluray = true });

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.True(_ui.Wrote("ffmpeg is not installed"));
        Assert.True(_ui.Wrote("No subtitle tracks were saved"));
    }

    [Fact]
    public void Bluray_FailingFfmpeg_LeavesNoPartialFiles_AndFinishes()
    {
        _config.FfmpegPath = "ffmpeg.exe";
        _config.FfprobePath = "ffprobe.exe";
        _runner.FfprobeJson = WinstanleyProbe;
        _runner.FfmpegExitCode = 1;
        _runner.MkvFiles["title_t00.mkv"] = 9;
        var pipeline = CreatePipeline(new RipOptions { Title = "Heat", Bluray = true });

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Empty(Directory.GetFiles(_temp.Combine("Out", "Heat"), "*.sup", SearchOption.AllDirectories));
    }

    [Fact]
    public void UnmarkedBluray_IsSpottedBySize_AndSwitchedWhenTheUserAgrees()
    {
        _config.FfmpegPath = "";
        _runner.MkvFiles["title_t00.mkv"] = 9;
        var pipeline = CreatePipeline(new RipOptions { Title = "Ran" });
        pipeline.DvdTitleLimitBytes = 5;
        _ui.ConfirmAnswers.Enqueue(true); // start the rip
        _ui.ConfirmAnswers.Enqueue(true); // switch to Blu-ray

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Contains(_ui.ConfirmPrompts, p => p.Contains("looks like a Blu-ray"));
        Assert.Contains("--subtitle scan", _runner.Calls.Single(c => c.FileName == "HandBrakeCLI.exe").Arguments);
        Assert.True(File.Exists(Path.Combine(_temp.Combine("Out", "Ran"), "Ran-Feature-BluRay.mp4")));
    }

    [Fact]
    public void UnmarkedBluray_UserSaysNo_StaysInDvdMode()
    {
        _runner.MkvFiles["title_t00.mkv"] = 9;
        var pipeline = CreatePipeline(new RipOptions { Title = "Ran" });
        pipeline.DvdTitleLimitBytes = 5;
        _ui.ConfirmAnswers.Enqueue(true);
        _ui.ConfirmAnswers.Enqueue(false);

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Contains("--all-subtitles", _runner.Calls.Single(c => c.FileName == "HandBrakeCLI.exe").Arguments);
    }

    [Fact]
    public void Dvd_UnderTheLimit_IsNotAsked()
    {
        _runner.MkvFiles["title_t00.mkv"] = 4;
        var pipeline = CreatePipeline(new RipOptions { Title = "Ran" });
        pipeline.DvdTitleLimitBytes = 5;

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.DoesNotContain(_ui.ConfirmPrompts, p => p.Contains("Blu-ray"));
    }

    [Fact]
    public void Extras_GetNumberedNames_CarryingOnAfterExistingOnes()
    {
        var final = CreateLibrary("Heat", Path.Combine("extras", "Heat-Extra01.mp4"), Path.Combine("extras", "Heat-title_t05.mp4"));
        _runner.MkvFiles["title_t00.mkv"] = 9;
        _runner.MkvFiles["title_t02.mkv"] = 2;
        _runner.MkvFiles["title_t01.mkv"] = 3;
        _ui.ConfirmAnswers.Enqueue(true);
        var pipeline = CreatePipeline(new RipOptions { Title = "Heat" });

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Equal(3, new FileInfo(Path.Combine(final, "extras", "Heat-Extra02.mp4")).Length);   // title_t01 first
        Assert.Equal(2, new FileInfo(Path.Combine(final, "extras", "Heat-Extra03.mp4")).Length);
        Assert.True(File.Exists(Path.Combine(final, "extras", "Heat-title_t05.mp4")), "an older extra keeps its name");
    }

    [Fact]
    public void PartialSave_StopsBeforeEncoding_KeepingTheMkvs()
    {
        // Little Big Man: the film failed, only the trailer was saved, MakeMKV still exited 0
        _runner.MkvFiles["Little Big Man_t01.mkv"] = 2;
        _runner.MakeMkvOutput = "Failed to save title 0 to file C:/Video/Little Big Man/Little Big Man_t00.mkv\nCopy complete. 1 titles saved, 1 failed.";
        var pipeline = CreatePipeline(new RipOptions { Title = "Little Big Man", Bluray = true });

        Assert.Equal(RipResult.Cancelled, pipeline.Run());
        Assert.Contains(_ui.ConfirmPrompts, p => p.Contains("saved only 1 of 2 titles"));
        Assert.DoesNotContain(_runner.Calls, c => c.FileName == "HandBrakeCLI.exe");
        Assert.True(File.Exists(Path.Combine(_temp.Combine("Video", "Little Big Man"), "Little Big Man_t01.mkv")));
        Assert.False(Directory.Exists(_temp.Combine("Out", "Little Big Man")) &&
                     Directory.GetFiles(_temp.Combine("Out", "Little Big Man"), "*-Feature*").Length > 0);
    }

    [Fact]
    public void PartialSave_UserCarriesOn_EncodesWhatWasSaved()
    {
        _runner.MkvFiles["title_t01.mkv"] = 2;
        _runner.MakeMkvOutput = "Copy complete. 1 titles saved, 1 failed.";
        _ui.ConfirmAnswers.Enqueue(true); // start
        _ui.ConfirmAnswers.Enqueue(true); // carry on
        var pipeline = CreatePipeline(new RipOptions { Title = "Heat" });

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Single(_runner.Calls, c => c.FileName == "HandBrakeCLI.exe");
        Assert.Equal("1 of 2 titles on the disc could not be saved.", pipeline.Summary.Warning);
    }

    [Theory]
    [InlineData("Copy complete. 3 titles saved.", 0, 0)]
    [InlineData("Copy complete. 3 titles saved, 2 failed.", 3, 2)]
    [InlineData("Copy complete. 1 title saved, 1 failed.", 1, 1)]
    [InlineData("", 0, 0)]
    public void SaveSummary_ReadsMakeMkvsLastLine(string output, int saved, int failed)
    {
        var s = MakeMkvSaveSummary.Parse(output);
        Assert.Equal((saved, failed), (s.Saved, s.Failed));
    }

    [Fact]
    public void Series_TitlesOnTheDiscTwice_AreEncodedOnce_AndAllMkvsRemoved()
    {
        var one = new byte[2 * 1024 * 1024];
        var two = new byte[2 * 1024 * 1024];
        new Random(1).NextBytes(one);
        new Random(2).NextBytes(two);
        _runner.MkvData["B1_t00.mkv"] = one.Concat(two).ToArray();
        _runner.MkvData["B2_t01.mkv"] = one;
        _runner.MkvData["B4_t02.mkv"] = two;
        _runner.MkvData["B3_t03.mkv"] = one;
        var result = CreatePipeline(new RipOptions { Title = "Chappelle's Show", Series = true, Season = 1 }).Run();

        Assert.Equal(RipResult.Success, result);
        Assert.Equal(2, _runner.Calls.Count(c => c.FileName == "HandBrakeCLI.exe"));
        Assert.Equal(2, Directory.GetFiles(_temp.Combine("Out", "Chappelle's Show"), "*.mp4").Length);
        Assert.True(_ui.Wrote("Encoding file 2 of 2"));
        Assert.True(_ui.Wrote("Not encoded: B3_t03.mkv is the same video as B2_t01.mkv"));
        Assert.False(Directory.Exists(_temp.Combine("Video", "Chappelle's Show")));
    }

    [Fact]
    public void MakeMkvStalls_SaysSo_ThenSaysItWorksAgain()
    {
        _runner.MkvFiles["title_t00.mkv"] = 5;
        var pipeline = CreatePipeline(new RipOptions { Title = "Heat" });
        pipeline.StallLimit = TimeSpan.FromMilliseconds(100);
        pipeline.StallCheckEvery = TimeSpan.FromMilliseconds(20);
        _runner.WhileMakeMkvRuns = output =>
        {
            Assert.True(SpinWait.SpinUntil(() => _ui.Stalls.Any(s => s != null), 10_000));
            // Moves on until the watch has seen it
            var percent = 0;
            Assert.True(SpinWait.SpinUntil(() =>
            {
                output?.Invoke($"Current progress - {percent++ % 100}%  , Total progress - 1% ");
                Thread.Sleep(5);
                return _ui.Stalls.Contains(null);
            }, 10_000));
        };

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.True(_ui.Wrote("STALLED: MakeMKV has not saved anything"));
        Assert.True(_ui.Wrote("MakeMKV is working again."));
        Assert.Contains("STALLED", File.ReadAllText(pipeline.LogFilePath));
    }

    [Fact]
    public void NothingSavedForALongTime_WhilePercentagesCreep_SaysItIsVerySlow_Once()
    {
        _runner.MkvFiles["title_t00.mkv"] = 5;
        var pipeline = CreatePipeline(new RipOptions { Title = "Heat" });
        pipeline.SlowStartLimit = TimeSpan.FromMilliseconds(100);
        pipeline.StallCheckEvery = TimeSpan.FromMilliseconds(20);
        _runner.WhileMakeMkvRuns = output =>
        {
            output?.Invoke("Current progress - 3%  , Total progress - 0% ");
            Thread.Sleep(600);
        };

        Assert.Equal(RipResult.Success, pipeline.Run());
        Assert.Single(_ui.Messages, m => m.Message.Contains("VERY SLOW: nothing has been saved"));
        Assert.Empty(_ui.Stalls);
        Assert.Contains("VERY SLOW", File.ReadAllText(pipeline.LogFilePath));
    }

    [Fact]
    public void QuickRip_NeverReportsAStall()
    {
        _runner.MkvFiles["title_t00.mkv"] = 5;
        CreatePipeline(new RipOptions { Title = "Heat" }).Run();
        Assert.Empty(_ui.Stalls);
        Assert.False(_ui.Wrote("VERY SLOW"));
    }
}
