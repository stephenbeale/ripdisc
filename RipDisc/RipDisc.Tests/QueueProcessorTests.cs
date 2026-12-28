using RipDisc.Core;

namespace RipDisc.Tests;

public sealed class QueueProcessorTests : IDisposable
{
    private readonly TempDir _temp = new();
    private readonly FakeRipUI _ui = new();
    private readonly FakeProcessRunner _runner = new();
    private readonly FakeRipEnvironment _environment = new();
    private readonly RipConfig _config;
    private readonly List<string> _encodedTitles = new();

    public QueueProcessorTests()
    {
        _config = new RipConfig
        {
            TempRoot = _temp.Combine("Video"),
            MakeMkvPath = "makemkvcon64.exe",
            HandBrakePath = "HandBrakeCLI.exe"
        };
    }

    public void Dispose() => _temp.Dispose();

    private QueueProcessor CreateProcessor(bool openFolder = true) => new(_config, _ui, (options, entry) =>
    {
        _encodedTitles.Add(options.Title);
        var paths = new RipPaths
        {
            DriveLetter = "D:",
            OutputDriveLetter = "X:",
            MakeMkvOutputDir = entry.MakeMkvOutputDir,
            FinalOutputDir = _temp.Combine("Out", options.Title)
        };
        return new RipPipeline(options, _config, _ui, paths, _runner, _environment);
    }) { OpenFolderWhenDone = openFolder };

    private QueueEntry Enqueue(string title, int minutesAgo)
    {
        var mkvDir = _temp.Combine("Video", title);
        Directory.CreateDirectory(mkvDir);
        File.WriteAllBytes(Path.Combine(mkvDir, "title_t00.mkv"), new byte[10]);

        var entry = new QueueEntry
        {
            Title = title,
            MakeMkvOutputDir = mkvDir,
            QueuedAt = DateTime.Now.AddMinutes(-minutesAgo)
        };
        new RipQueue(_config.QueueFilePath).Append(entry);
        return entry;
    }

    [Fact]
    public void ProcessesEachJobOnce_AndDeletesTheQueue()
    {
        Enqueue("Alpha", 2);
        Enqueue("Beta", 1);

        var result = CreateProcessor().ProcessAll();

        Assert.Equal(RipResult.Success, result);
        // Before the fix the finished job was merged straight back in from the file and
        // re-encoded forever
        Assert.Equal(new[] { "Alpha", "Beta" }, _encodedTitles);
        Assert.False(File.Exists(_config.QueueFilePath));
    }

    [Fact]
    public void QueuedJob_KeepsTheStyleAndQualityPickedForIt()
    {
        var dir = _temp.Combine("Video", "Alpha");
        var paths = new RipPaths { DriveLetter = "D:", OutputDriveLetter = "X:", MakeMkvOutputDir = dir, FinalOutputDir = _temp.Combine("Out", "Alpha") };
        _runner.MkvFiles["title_t00.mkv"] = 1;
        var options = new RipOptions { Title = "Alpha", Queue = true, LibraryStyle = "plex", Quality = "high" };
        var ripped = new RipPipeline(options, _config, _ui, paths, _runner, _environment);
        Assert.Equal(RipResult.Success, ripped.Run());
        Assert.True(ripped.Summary.Queued);
        Assert.Equal("plex", new RipQueue(_config.QueueFilePath).Read().Single().LibraryStyle);

        Assert.Equal(RipResult.Success, CreateProcessor().ProcessAll());
        Assert.True(File.Exists(_temp.Combine("Out", "Alpha", "Alpha.mp4")));
        Assert.False(_config.PlexStyle);
        Assert.Contains("--preset \"HQ 1080p30 Surround\"", _runner.Calls.Last(c => c.FileName == "HandBrakeCLI.exe").Arguments);
    }

    [Fact]
    public void FailedJob_StopsAndKeepsRemainingJobs()
    {
        Enqueue("Alpha", 2);
        Enqueue("Beta", 1);
        _runner.HandBrakeExitCode = _ => 1;

        var processor = CreateProcessor();
        var result = processor.ProcessAll();

        Assert.Equal(RipResult.Failed, result);
        Assert.StartsWith("Alpha: ", processor.Summary.Problem);
        Assert.Equal(new[] { "Alpha" }, _encodedTitles);
        Assert.Equal(new[] { "Alpha", "Beta" }, new RipQueue(_config.QueueFilePath).Read().Select(e => e.Title));
    }

    [Fact]
    public void OpenFolderOff_ListsEachJobsFolderWithoutOpeningIt()
    {
        Enqueue("Alpha", 2);
        Enqueue("Beta", 1);
        var processor = CreateProcessor(openFolder: false);

        Assert.Equal(RipResult.Success, processor.ProcessAll());

        Assert.Empty(_environment.Opened);
        Assert.Equal(new[] { _temp.Combine("Out", "Alpha"), _temp.Combine("Out", "Beta") }, processor.FoldersToOpen);
        Assert.Equal(new RipSummary { Rips = 2, Files = 2, Bytes = 20 }, processor.Summary);
    }

    [Fact]
    public void NoQueueFile_Fails()
    {
        Assert.Equal(RipResult.Failed, CreateProcessor().ProcessAll());
        Assert.True(_ui.Wrote("No queue file found."));
    }
}
