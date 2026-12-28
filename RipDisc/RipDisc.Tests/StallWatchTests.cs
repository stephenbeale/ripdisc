using RipDisc.Core;

namespace RipDisc.Tests;

public class StallWatchTests
{
    private static readonly DateTime Start = new(2026, 12, 28, 15, 45, 0);
    private readonly StallWatch _watch = new(TimeSpan.FromMinutes(5), Start);
    private static DateTime At(double minutes) => Start.AddMinutes(minutes);

    [Fact]
    public void NothingAtAll_StallsAtTheLimit_AndSaysSoOnce()
    {
        Assert.Equal((null, false), _watch.Check(0, At(4.9)));
        Assert.Equal((TimeSpan.FromMinutes(5), true), _watch.Check(0, At(5)));
        Assert.Equal((TimeSpan.FromMinutes(94), false), _watch.Check(0, At(94)));
    }

    [Fact]
    public void SavedBytes_CountAsProgress_AndEndAStall()
    {
        _watch.Check(100, At(4));
        Assert.Null(_watch.Check(100, At(8)).Idle);
        Assert.NotNull(_watch.Check(100, At(9)).Idle);
        Assert.Equal((null, true), _watch.Check(200, At(10)));
        Assert.Equal((null, false), _watch.Check(300, At(11)));
    }

    [Fact]
    public void OnlyAChangedPercentageCounts_NotReadErrorsOrRepeats()
    {
        _watch.Line("Current progress - 1%  , Total progress - 0% ", At(1));
        _watch.Line("Current progress - 1%  , Total progress - 0% ", At(4));
        _watch.Line("Error 'Scsi error - MEDIUM ERROR' occurred while reading", At(5));
        Assert.True(_watch.Check(0, At(6)).Changed);
        _watch.Line("Current progress - 2%  , Total progress - 0% ", At(7));
        Assert.Equal((null, true), _watch.Check(0, At(7)));
    }

    [Fact]
    public void SavedBytes_SeesAFileStillBeingWritten()
    {
        using var temp = new TempDir();
        Assert.Equal(0, StallWatch.SavedBytes(temp.Combine("missing")));
        using var writing = new FileStream(temp.Combine("a_t00.mkv"), FileMode.Create, FileAccess.Write, FileShare.Read);
        writing.Write(new byte[5000]);
        writing.Flush();
        File.WriteAllBytes(temp.Combine("note.txt"), new byte[10]);
        Assert.Equal(5000, StallWatch.SavedBytes(temp.Path));
    }
}
