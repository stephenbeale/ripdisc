using RipDisc.Core;

namespace RipDisc.Tests;

public sealed class DiscTitlesTests : IDisposable
{
    private const long MB = 1_000_000;
    private readonly TempDir _temp = new();
    private readonly FakeRipUI _ui = new();
    private readonly FakeProcessRunner _runner = new();
    private DateTime _now = new(2026, 12, 28, 15, 45, 0);

    public void Dispose() => _temp.Dispose();

    private static TimeSpan S(int seconds) => TimeSpan.FromSeconds(seconds);

    // Sizes of the real disc: t00 is t01-t07 joined, t08-t11 are t01-t04 again, t13 is t12
    private static readonly (long Bytes, int Seconds)[] Chappelle =
    {
        (7_222_807_646, 9310), (1_119_885_429, 1420), (869_135_428, 1190), (1_116_855_473, 1400), (952_610_926, 1290), (998_234_848, 1300),
        (1_083_648_143, 1360), (1_082_443_063, 1350), (1_119_885_429, 1420), (869_135_428, 1190), (1_116_855_473, 1400), (952_610_926, 1290),
        (261_679_305, 330), (261_679_305, 330)
    };

    private static string Info((long Bytes, int Seconds)[] titles) => string.Join("\r\n", titles.SelectMany((t, i) => new[]
    {
        $"TINFO:{i},8,0,\"4\"", $"TINFO:{i},9,0,\"{S(t.Seconds):h\\:mm\\:ss}\"", $"TINFO:{i},10,0,\"1.0 GB\"", $"TINFO:{i},11,0,\"{t.Bytes}\"",
        $"TINFO:{i},27,0,\"B{i + 1}_t{i:00}.mkv\"", $"SINFO:{i},0,1,6201,\"Video\"", $"SINFO:{i},1,3,0,\"eng\""
    }));

    private static int[] Skipped(IReadOnlyList<DiscTitle> titles, bool series) =>
        DiscTitles.Repeats(titles, series).Select(s => s.Title.Id).OrderBy(i => i).ToArray();

    [Fact]
    public void Parse_ReadsRealMakeMkvLines()
    {
        // MakeMKV v1.18.4, a DVD saved as a folder
        var title = Assert.Single(DiscTitles.Parse(
            "MSG:3028,0,3,\"Title #1 was added (52 cell(s), 3:21:09)\",\"x\"\r\nTCOUNT:1\r\nTINFO:0,8,0,\"52\"\r\nTINFO:0,9,0,\"3:21:09\"\r\nTINFO:0,10,0,\"4.3 GB\"\r\nTINFO:0,11,0,\"4680652800\"\r\nTINFO:0,27,0,\"A1_t00.mkv\"\r\nSINFO:0,0,1,6201,\"Video\"\r\nSINFO:0,0,5,0,\"V_MPEG2\"\r\nSINFO:0,0,13,0,\"7.5 Mb/s\""));
        Assert.Equal(new DiscTitle(0, 4680652800, new TimeSpan(3, 21, 9), "A1_t00.mkv", "0.1=Video|0.5=V_MPEG2"), title);
        Assert.Empty(DiscTitles.Parse("MSG:5010,0,0,\"Failed to open disc\""));
    }

    [Theory]
    [InlineData("Title #1 was added (52 cell(s), 3:21:09)", 12069)]
    [InlineData("Title #1 was added (1 cell(s), 0:27:34)", 1654)]
    [InlineData("Title #3 has length of 12 seconds and was skipped", null)]
    public void AddedLength_ReadsTheLine(string line, int? seconds) =>
        Assert.Equal(seconds, (int?)DiscTitles.AddedLength(line)?.TotalSeconds);

    [Fact]
    public void RealDisc_SkipsCopiesAndPlayAll_FilmKeepsTheLongTitle()
    {
        var titles = DiscTitles.Parse(Info(Chappelle));
        Assert.Equal(new[] { 0, 8, 9, 10, 11, 13 }, Skipped(titles, series: true));
        Assert.Equal(new[] { 8, 9, 10, 11, 13 }, Skipped(titles, series: false));
    }

    [Fact]
    public void SameLengthOnly_OrOtherTracks_IsNotACopy()
    {
        var a = new DiscTitle(0, 900 * MB, S(1320), "a", "eng");
        Assert.Empty(DiscTitles.Repeats(new[] { a, a with { Id = 1, Bytes = 900 * MB + 2048 } }, true));
        Assert.Empty(DiscTitles.Repeats(new[] { a, a with { Id = 1, Tracks = "fra" } }, true));
        Assert.Empty(DiscTitles.Repeats(new[] { a with { Bytes = 0 }, a with { Id = 1, Bytes = 0 } }, true));
    }

    [Fact]
    public void LongTitleWithMoreInIt_IsKept()
    {
        var titles = new[] { new DiscTitle(0, 2000 * MB, S(2900)), new DiscTitle(1, 900 * MB, S(1300)), new DiscTitle(2, 950 * MB, S(1400)) };
        Assert.Empty(DiscTitles.Repeats(titles, true));
    }

    [Fact]
    public void WorthListing_OnlyWhenItSavesTime()
    {
        var real = Chappelle.Select(t => S(t.Seconds)).ToList();
        Assert.True(DiscTitles.WorthListing(real, true, S(85)));
        Assert.False(DiscTitles.WorthListing(real, true, S(491)));                     // too slow to open over and over
        Assert.False(DiscTitles.WorthListing(new[] { S(1300), S(1310), S(1320) }, true, S(85))); // an ordinary disc
        Assert.False(DiscTitles.WorthListing(new[] { S(1300), S(1310), S(1300) }, true, S(85))); // two of one length by chance
        Assert.False(DiscTitles.WorthListing(Array.Empty<TimeSpan>(), true, S(85)));   // Blu-ray lines give no lengths
    }

    [Theory]
    [InlineData("PRGV:32768,65536,65536", "Current progress - 50%  , Total progress - 100%")]
    [InlineData("PRGV:0,0,0", null)]
    [InlineData("PRGT:5018,0,\"Scanning\"", null)]
    public void RobotProgress_ReadsLikeThePlainKind(string line, string? expected)
    {
        Assert.Equal(expected, DiscTitles.AsPlainProgress(line));
        if (expected != null)
            Assert.NotNull(ToolProgress.Parse(expected));
    }

    // ---- through the pipeline, with a stand-in that answers as MakeMKV does ----

    private (int ExitCode, string Output) FakeMakeMkv(string arguments, Action<string> output, CancellationToken token, (long Bytes, int Seconds)[] titles, string? info = null, int failing = -1)
    {
        if (arguments.StartsWith("-r info"))
            return (0, info ?? Info(titles));
        var which = arguments.Split(' ')[2];
        var folder = arguments.Split('"')[1];
        output(DiscTitles.PlainProgress(100, 100));
        foreach (var t in titles)
            output($"Title #1 was added (1 cell(s), {S(t.Seconds):h\\:mm\\:ss})");
        _now += S(85);
        output($"Saving {(which == "all" ? titles.Length : 1)} titles into directory {folder}");
        var ids = which == "all" ? Enumerable.Range(0, titles.Length) : new[] { int.Parse(which) };
        var saved = 0;
        foreach (var id in ids)
        {
            // Single runs name the file t00 here, so the pipeline has to put the number right
            File.WriteAllText(Path.Combine(folder, $"B{id + 1}_t{(which == "all" ? id : 0):00}.mkv"), $"video {id}");
            token.ThrowIfCancellationRequested();
            if (id == failing)
                File.Delete(Path.Combine(folder, $"B{id + 1}_t{(which == "all" ? id : 0):00}.mkv"));
            else
                saved++;
            output(DiscTitles.PlainProgress(100, 100));
        }
        return (0, $"Copy complete. {saved} titles saved, {ids.Count() - saved} failed.");
    }

    private RipPipeline Pipeline(int makeMkvRunning = 1)
    {
        var config = new RipConfig { TempRoot = _temp.Combine("Video"), MakeMkvPath = "makemkvcon64.exe", HandBrakePath = "HandBrakeCLI.exe" };
        var paths = new RipPaths { DriveLetter = "D:", OutputDriveLetter = "X:", MakeMkvOutputDir = _temp.Combine("Video", "Show"), FinalOutputDir = _temp.Combine("Out", "Show") };
        return new RipPipeline(new RipOptions { Title = "Show", Series = true, Season = 1 }, config, _ui, paths, _runner, new FakeRipEnvironment())
        {
            MakeMkvRunning = () => makeMkvRunning,
            Clock = () => _now
        };
    }

    private string[] MakeMkvRuns => _runner.Calls.Where(c => c.FileName.Contains("makemkvcon")).Select(c => c.Arguments.StartsWith("-r") ? "info" : c.Arguments.Split(' ')[2]).ToArray();
    private string[] Encoded => Directory.GetFiles(_temp.Combine("Out", "Show")).Select(f => File.ReadAllText(f).Trim('\0')).ToArray();
    private int EncodeRuns => _runner.Calls.Count(c => c.FileName.StartsWith("HandBrake"));

    [Fact]
    public void Pipeline_CopiesOnlyWhatIsNeeded_WithTheRightNames_AndOneProgressBar()
    {
        _runner.MakeMkv = (a, o, t) => FakeMakeMkv(a, o, t, Chappelle);
        Assert.Equal(RipResult.Success, Pipeline().Run());

        Assert.Equal(new[] { "all", "info", "1", "2", "3", "4", "5", "6", "7", "12" }, MakeMkvRuns);
        Assert.True(_ui.Wrote("Not copied: B9_t08.mkv is the same size, length and tracks as B2_t01.mkv"));
        Assert.True(_ui.Wrote("Not copied: B1_t00.mkv is 7 of the other titles joined together"));
        Assert.Equal(new[] { "t01", "t02", "t03", "t04", "t05", "t06", "t07", "t12" },
            Directory.GetFiles(_temp.Combine("Out", "Show"), "*.mp4").Select(f => Path.GetFileNameWithoutExtension(f)[^3..]).OrderBy(n => n));

        // The bar only goes forward once copying has begun, and ends full
        var reader = new ToolProgressReader();
        var bar = _ui.ProcessOutput.Select(reader.Read).Where(p => p is { Scanning: false }).Select(p => p!.Percent).ToList();
        Assert.Equal(bar.OrderBy(p => p), bar);
        Assert.Equal(100, bar.Last());
    }

    [Fact]
    public void Pipeline_AnotherRipRunning_CopiesEverythingInOneGo()
    {
        _runner.MakeMkv = (a, o, t) => FakeMakeMkv(a, o, t, Chappelle);
        Assert.Equal(RipResult.Success, Pipeline(makeMkvRunning: 2).Run());
        Assert.Equal(new[] { "all" }, MakeMkvRuns);
        Assert.Equal(14, EncodeRuns);
    }

    [Fact]
    public void Pipeline_OrdinaryDisc_IsCopiedAsBefore()
    {
        _runner.MakeMkv = (a, o, t) => FakeMakeMkv(a, o, t, new[] { (900 * MB, 1300), (910 * MB, 1310), (920 * MB, 1320) });
        Assert.Equal(RipResult.Success, Pipeline().Run());
        Assert.Equal(new[] { "all" }, MakeMkvRuns);
    }

    [Theory]
    [InlineData("MSG:5010,0,0,\"Failed to open disc\"")] // no list
    [InlineData(null)]                                     // sizes differ after all
    public void Pipeline_ListDoesNotBearItOut_CopiesEverything(string? info)
    {
        var real = Chappelle.Select((t, i) => (t.Bytes + i * 50 * MB, t.Seconds)).ToArray();
        _runner.MakeMkv = (a, o, t) => FakeMakeMkv(a, o, t, real, info);
        Assert.Equal(RipResult.Success, Pipeline().Run());
        Assert.Equal(new[] { "all", "info", "all" }, MakeMkvRuns);
        Assert.Equal(14, EncodeRuns);
    }

    [Fact]
    public void Pipeline_ATitleThatFails_IsReportedAsAnIncompleteDisc()
    {
        _runner.MakeMkv = (a, o, t) => FakeMakeMkv(a, o, t, Chappelle, failing: 3);
        Assert.Equal(RipResult.Cancelled, Pipeline().Run()); // the default answer is to stop
        Assert.True(_ui.Wrote("INCOMPLETE DISC: MakeMKV saved 7 of 8 titles - 1 failed."));
        Assert.Equal(7, Directory.GetFiles(_temp.Combine("Video", "Show"), "*.mkv").Length);
    }

    [Fact]
    public void Pipeline_UserCancelsWhileCopyingOneByOne_Stops()
    {
        using var cancel = new CancellationTokenSource();
        _runner.MakeMkv = (a, o, t) =>
        {
            if (a.StartsWith("mkv dev:D: 2 "))
                cancel.Cancel();
            return FakeMakeMkv(a, o, t, Chappelle);
        };
        Assert.Equal(RipResult.Cancelled, Pipeline().Run(cancel.Token));
        Assert.Equal(new[] { "all", "info", "1", "2" }, MakeMkvRuns);
    }
}
