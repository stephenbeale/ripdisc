using RipDisc.Core;

namespace RipDisc.Tests;

public sealed class RepeatedTitlesTests : IDisposable
{
    private const int MB = 1024 * 1024;
    private readonly TempDir _temp = new();

    public void Dispose() => _temp.Dispose();

    private static byte[] Video(int seed, int size = 2 * MB)
    {
        var data = new byte[size];
        new Random(seed).NextBytes(data);
        return data;
    }

    private string Save(string name, params byte[][] parts)
    {
        var path = _temp.Combine(name);
        File.WriteAllBytes(path, parts.SelectMany(p => p).ToArray());
        return path;
    }

    private string[] Repeats(bool series) =>
        RepeatedTitles.Find(Directory.GetFiles(_temp.Path), series).Select(r => Path.GetFileName(r.File)).OrderBy(n => n).ToArray();

    [Fact]
    public void ChappellesShow_CopiesAndPlayAll_AreFound_EpisodesAndExtraKept()
    {
        // As on the real disc: t00 is everything, t01-t03 the episodes, t08-t10 the same again
        var (one, two, three) = (Video(1), Video(2, 2 * MB + 700), Video(3, 3 * MB));
        Save("B1_t00.mkv", new byte[1232], one, two, three);
        Save("B2_t01.mkv", one);
        Save("B4_t02.mkv", two);
        Save("B6_t03.mkv", three);
        Save("B3_t08.mkv", one);
        Save("B5_t09.mkv", new byte[1], two); // one byte more in the header
        Save("B7_t10.mkv", three);
        Save("A1_t12.mkv", Video(9));

        Assert.Equal(new[] { "B1_t00.mkv", "B3_t08.mkv", "B5_t09.mkv", "B7_t10.mkv" }, Repeats(series: true));
    }

    [Fact]
    public void Film_ItsPartsDoNotMakeItARepeat()
    {
        Save("title_t00.mkv", Video(1), Video(2));
        Save("title_t01.mkv", Video(1));
        Save("title_t02.mkv", Video(2));
        Assert.Empty(Repeats(series: false));
        Assert.Equal(new[] { "title_t00.mkv" }, Repeats(series: true));
    }

    [Fact]
    public void SameSize_DifferentVideo_IsKept()
    {
        Save("title_t00.mkv", Video(1));
        Save("title_t01.mkv", Video(2));
        Assert.Empty(Repeats(series: true));
    }

    [Fact]
    public void SameSize_PartlyDifferentVideo_IsKept()
    {
        var other = Video(1);
        Video(5, MB / 2).CopyTo(other, MB);
        Save("title_t00.mkv", Video(1));
        Save("title_t01.mkv", other);
        Assert.Empty(Repeats(series: true));
    }

    [Fact]
    public void LongTitleWithSomethingOfItsOwn_IsKept()
    {
        Save("title_t00.mkv", Video(1), Video(2), Video(3));
        Save("title_t01.mkv", Video(1));
        Save("title_t02.mkv", Video(2));
        Assert.Empty(Repeats(series: true));
    }

    [Fact]
    public void EmptyData_ProvesNothing()
    {
        Save("title_t00.mkv", new byte[2 * MB]);
        Save("title_t01.mkv", new byte[2 * MB]);
        Assert.Empty(Repeats(series: true));
    }

    [Fact]
    public void AFileThatCannotBeRead_MeansNothingIsLeftOut()
    {
        Save("title_t00.mkv", Video(1));
        var locked = Save("title_t01.mkv", Video(1));
        using var hold = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Assert.Empty(Repeats(series: true));
    }
}
