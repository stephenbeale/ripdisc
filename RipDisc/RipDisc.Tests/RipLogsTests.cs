using RipDisc.Core;

namespace RipDisc.Tests;

public sealed class RipLogsTests : IDisposable
{
    private readonly TempDir _temp = new();
    public void Dispose() => _temp.Dispose();

    private void Log(string name, params string[] lines) =>
        File.WriteAllLines(_temp.Combine(name), lines.Select(l => "[2026-12-27 14:42:57] " + l));

    [Fact]
    public void Recent_SaysWhatEachRipWas_AndHowItEnded_NewestFirst()
    {
        Log("The World at War_disc1_20261227_144257.log", "========== RIP SESSION STARTED ==========", "Title: The World at War", "Disc: 1", "Season: 5");
        Log("Film_disc1_20261226_100000.log", "Title: Film", "Disc: 1", "========== RIP SESSION COMPLETE ==========", "Log file: x");
        Log("Otis Redding_Best_20261225_100000.log", "Album: The Best", "Artist: Otis Redding", "========== ERROR ==========", "Message: x");
        Log("Odd name.log", "nothing known");
        var logs = RipLogs.Recent(new[] { _temp.Path, _temp.Path, _temp.Combine("nowhere") }).Where(l => l.What != "Odd name").ToList();
        Assert.Equal(new[] { ("The World at War S5 D1", LogResult.NotFinished), ("Film D1", LogResult.Finished), ("Otis Redding - The Best", LogResult.Failed) },
            logs.Select(l => (l.What, l.Result)));
        Assert.Equal(new DateTime(2026, 12, 27, 14, 42, 57), logs[0].When);
    }

    [Fact]
    public void ReadText_WorksWhileARipWritesTheLog_AndShortensALongOne()
    {
        var path = _temp.Combine("a.log");
        using var writer = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read);
        writer.Write("start-0123456789"u8);
        writer.Flush();
        Assert.Equal("start-0123456789", RipLogs.ReadText(path));
        Assert.EndsWith("0123456789", RipLogs.ReadText(path, most: 10));
        Assert.DoesNotContain("start", RipLogs.ReadText(path, most: 10));
        Assert.StartsWith("The log could not be read", RipLogs.ReadText(_temp.Combine("none.log")));
    }
}
