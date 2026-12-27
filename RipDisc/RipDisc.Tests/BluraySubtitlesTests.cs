using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class BluraySubtitlesTests
{
    private static SubtitleStream S(int i, string lang = "eng", bool forced = false, string codec = BluraySubtitles.PgsCodec) => new(i, codec, lang, forced);

    [Fact]
    public void ParseFfprobeJson_ReadsIndexCodecLanguageForced()
    {
        var json = "{\"streams\":[{\"index\":2,\"codec_name\":\"hdmv_pgs_subtitle\",\"tags\":{\"language\":\"eng\"},\"disposition\":{\"forced\":1}},{\"index\":3,\"codec_name\":\"dvd_subtitle\"}]}";
        var s = BluraySubtitles.ParseFfprobeJson(json);
        Assert.Equal(new[] { S(2, "eng", true), S(3, "", false, "dvd_subtitle") }, s);
    }

    [Theory]
    [InlineData("")]
    [InlineData("not json")]
    [InlineData("{\"streams\":5}")]
    public void ParseFfprobeJson_BadOutput_GivesNothing(string json) => Assert.Empty(BluraySubtitles.ParseFfprobeJson(json));

    [Fact]
    public void SelectToKeep_EnglishAndForced_NotOtherLanguagesOrDvdSubs()
    {
        var keep = BluraySubtitles.SelectToKeep(new[] { S(3), S(4, "fra"), S(5, "eng", true), S(6, "deu", true), S(7, "eng", false, "dvd_subtitle") });
        Assert.Equal(new[] { 3, 5, 6 }, keep.Select(k => k.Index));
    }

    [Fact]
    public void SelectToKeep_NoEnglish_KeepsAll() =>
        Assert.Equal(new[] { 3, 4 }, BluraySubtitles.SelectToKeep(new[] { S(3, "fra"), S(4, "deu") }).Select(k => k.Index));

    [Fact]
    public void SidecarNames_FollowJellyfinNaming_AndAvoidTakenNames()
    {
        var names = BluraySubtitles.SidecarNames("title_t00", new[] { S(3), S(5, "eng", true), S(7), S(8, "") }, new[] { "title_t00.eng.2.sup" });
        Assert.Equal(new[] { "title_t00.eng.sup", "title_t00.eng.forced.sup", "title_t00.eng.3.sup", "title_t00.und.sup" }, names.Select(n => n.FileName));
    }

    [Fact]
    public void FfmpegArguments_OnePass_CopyOnly_NeverOverwrite()
    {
        var args = BluraySubtitles.FfmpegArguments(@"C:\v\t.mkv", @"F:\Film", new[] { new SubtitleSidecar(2, "a.eng.sup"), new SubtitleSidecar(4, "a.eng.forced.sup") });
        Assert.Equal(@"-v error -n -i ""C:\v\t.mkv"" -map 0:2 -c copy ""F:\Film\a.eng.sup"" -map 0:4 -c copy ""F:\Film\a.eng.forced.sup""", args);
    }

    [Fact]
    public void HelpLines_LinkByImdbId_OrTitleSearch()
    {
        Assert.Contains(BluraySubtitles.HelpLines("Million Dollar Baby", "tt0405159", new[] { "x.eng.sup" }),
            l => l.Contains("https://www.opensubtitles.org/en/search/sublanguageid-eng/imdbid-0405159"));
        var lines = BluraySubtitles.HelpLines("Ran & Kagemusha", null, Array.Empty<string>());
        Assert.Contains(lines, l => l.Contains("moviename-Ran%20%26%20Kagemusha"));
        Assert.Contains(lines, l => l.Contains("No subtitle tracks were saved"));
    }

    [Fact]
    public void ExtraNames_StartAt01_AndCarryOn()
    {
        var dir = Path.Combine(Path.GetTempPath(), "ripdisc-extras-" + Guid.NewGuid().ToString("N"));
        try
        {
            Assert.Equal("Film (2004)-Extra01.mp4", ExtraNames.Next(dir, "Film (2004)", ".mp4"));
            Directory.CreateDirectory(dir);
            foreach (var n in new[] { "Film (2004)-Extra01.mp4", "Film (2004)-Extra03.mkv", "Other-Extra07.mp4" })
                File.WriteAllText(Path.Combine(dir, n), "x");
            Assert.Equal("Film (2004)-Extra04.mp4", ExtraNames.Next(dir, "Film (2004)", ".mp4"));
            Assert.Equal("Film (2004)-Extra05.mp4", ExtraNames.Next(dir, "Film (2004)", ".mp4", new[] { "Film (2004)-Extra04.mp4" }));
        }
        finally
        {
            if (Directory.Exists(dir)) Directory.Delete(dir, true);
        }
    }
}
