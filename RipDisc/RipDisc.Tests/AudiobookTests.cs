using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public sealed class AudiobookTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "ripdisc-book-" + Guid.NewGuid().ToString("N"));
    public void Dispose() { if (Directory.Exists(_root)) Directory.Delete(_root, true); }
    private string Folder(params string[] parts) => Directory.CreateDirectory(Path.Combine(parts.Prepend(_root).ToArray())).FullName;

    [Theory]
    [InlineData("F:", "Teach Yourself", "Complete French", true, @"F:\Audiobooks\Teach Yourself\Complete French")]
    [InlineData("F:", "", "Dr. Who: The Movie", true, @"F:\Audiobooks\Dr Who The Movie")]
    [InlineData("F:", "AC/DC", "Live", false, @"F:\Music\ACDC\Live")]
    [InlineData(@"D:\Talk\", "A", "B", true, @"D:\Talk\A\B")]
    public void Folders_AreTheScripts(string place, string author, string title, bool book, string expected) =>
        Assert.Equal(expected, AudiobookSet.TitleFolder(place, author, title, book));

    [Fact]
    public void Discs_OnlyCountsThoseWithAudio_AndNextFillsTheGap()
    {
        foreach (var disc in new[] { 1, 3, 4 })
            File.WriteAllText(Path.Combine(Folder("French", $"Disc {disc}"), "French - Disc 1 - 01.mp3"), "x");
        File.WriteAllText(Path.Combine(Folder("French", "Disc 2"), "notes.log"), "x");
        var have = AudiobookSet.Discs(Path.Combine(_root, "French"));
        Assert.Equal(new[] { 1, 3, 4 }, have);
        Assert.Equal(2, AudiobookSet.Next(have, 4));
        Assert.Equal("Discs 1, 3, 4 of 8 are there already.", AudiobookSet.Describe(have, 8));
        Assert.Empty(AudiobookSet.Discs(Path.Combine(_root, "none")));
    }

    [Theory]
    [InlineData(0, 8, 1)]
    [InlineData(1, 8, 2)]
    [InlineData(8, 8, null)]
    [InlineData(8, 0, 9)]
    public void Next_StopsAtTheLastDisc(int have, int total, int? expected) =>
        Assert.Equal(expected, AudiobookSet.Next(Enumerable.Range(1, have).ToHashSet(), total));

    [Fact]
    public void FromFolder_ReadsTitleAndAuthorBack()
    {
        Assert.Equal(("Complete French", "Teach Yourself"), AudiobookSet.FromFolder(@"F:\Audiobooks\Teach Yourself\Complete French\Disc 1", @"F:\Audiobooks"));
        Assert.Equal(("Complete French", ""), AudiobookSet.FromFolder(@"F:\Audiobooks\Complete French", @"F:\Audiobooks"));
        Assert.Null(AudiobookSet.FromFolder(@"F:\Music\A\B", @"F:\Audiobooks"));
    }

    [Fact]
    public void Arguments_ForAnAudiobookInAFolder()
    {
        var args = RipAudioLauncher.BuildUnattendedArguments("x.ps1", new RipAudioOptions { Drive = "G:", OutputDrive = "F:", OutputFolder = @"F:\My Talk\", Audiobook = true, TotalDiscs = 8, DiscNum = 2, Album = "French" });
        Assert.Contains(@"-OutputFolder ""F:\My Talk"" -Audiobook -TotalDiscs 8 -album ""French"" -Disc 2", args);
        Assert.DoesNotContain("-OutputDrive", args);
    }

    [Fact]
    public void Outcome_KeepsWhyItStopped()
    {
        var outcome = new MusicOutcome();
        outcome.Read("STOPPED (no questions mode): the files of this disc are already there");
        Assert.Equal("the files of this disc are already there", outcome.Stopped);
    }

    // The example in MusicBrainz's own description of the disc ID
    [Fact]
    public void DiscId_IsMusicBrainzs()
    {
        var toc = new CdToc(1, 95462, new[] { 150, 15363, 32314, 46592, 63414, 80489 });
        Assert.Equal("49HHV7Eb8UKF3aQiNmu1GR8vKTY-", toc.DiscId);
        Assert.Equal("1+6+95462+150+15363+32314+46592+63414+80489", toc.Query);
    }

    private static byte[] Toc(params (int Control, int At)[] tracks)
    {
        var toc = new byte[4 + 8 * tracks.Length];
        (toc[2], toc[3]) = (1, (byte)(tracks.Length - 1));
        for (var i = 0; i < tracks.Length; i++)
        {
            var (control, at) = tracks[i];
            var e = 4 + 8 * i;
            (toc[e + 1], toc[e + 5], toc[e + 6], toc[e + 7]) = ((byte)(0x10 | control), (byte)(at / 4500), (byte)(at / 75 % 60), (byte)(at % 75));
        }
        return toc;
    }

    [Fact]
    public void Toc_IsReadFromWindowsAnswer()
    {
        var music = CdToc.Parse(Toc((0, 150), (0, 15363), (0, 95462)))!;
        Assert.Equal((1, 95462, 2), (music.First, music.LeadOut, music.Tracks));
        // An enhanced CD: its data session does not count
        var enhanced = CdToc.Parse(Toc((0, 150), (0, 15363), (4, 100000), (0, 120000)))!;
        Assert.Equal((88600, 2), (enhanced.LeadOut, enhanced.Tracks));
        Assert.Null(CdToc.Parse(Toc((4, 150), (0, 200000)))); // a DVD or data disc
        Assert.Null(CdToc.Parse(new byte[4]));
    }
}

public class DiscInfoFileTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "discinfo-" + Guid.NewGuid().ToString("N"));
    public void Dispose() { if (Directory.Exists(_folder)) Directory.Delete(_folder, true); }

    [Fact]
    public void Write_NamesOnlyWhenTheCdItselfIsKnown()
    {
        var match = new MusicMatch("Best", "The \"Doors\"", "", 1, 1, 2, "MusicBrainz") { Exact = true, ReleaseId = "r1", TrackNames = new[] { "Caf\u00e9", "Two" } };
        var path = DiscInfoFile.Write(_folder, "d:", "ID1-", match)!;
        Assert.Equal("D.json", Path.GetFileName(path));
        using (var doc = System.Text.Json.JsonDocument.Parse(File.ReadAllText(path)))
        {
            string? Get(string name) => doc.RootElement.GetProperty(name).GetString();
            Assert.Equal(("ID1-", "r1", "The \"Doors\"", "Best"), (Get("discId"), Get("releaseId"), Get("artist"), Get("album")));
            Assert.Equal(new[] { "Caf\u00e9", "Two" }, doc.RootElement.GetProperty("tracks").EnumerateArray().Select(t => t.GetString()));
        }
        using var alike = System.Text.Json.JsonDocument.Parse(File.ReadAllText(DiscInfoFile.Write(_folder, "D:", "ID2-", match with { Exact = false })!));
        Assert.Equal("ID2-", alike.RootElement.GetProperty("discId").GetString());
        Assert.Equal(0, alike.RootElement.GetProperty("tracks").GetArrayLength());
    }

    [Fact]
    public void Arguments_PassTheFileOnButNotForTheQueue()
    {
        var o = new RipAudioOptions { Drive = "D:", Album = "A", DiscInfo = @"C:\a b\D.json" };
        Assert.Contains(@"-DiscInfo ""C:\a b\D.json"" -Unattended", RipAudioLauncher.BuildUnattendedArguments("x.ps1", o));
        Assert.DoesNotContain("-DiscInfo", RipAudioLauncher.BuildUnattendedArguments("x.ps1", new RipAudioOptions { Album = "A", Queue = true, DiscInfo = "x" }));
    }
}

public class MusicGuessTests
{
    private static MusicMatch M(string title, int disc = 1, int discs = 1, bool exact = true, string artist = "The Doors") => new(title, artist, "2000", disc, discs, 17, "MusicBrainz") { Exact = exact };

    [Theory]
    [InlineData("The Best of The Doors", "The Best of The Doors")]
    [InlineData("Mellon Collie (disc 2: Twilight to Starlight)", "Mellon Collie")]
    [InlineData("The Wall [Disc 1] (2011 Remaster)", "The Wall")]
    [InlineData("Rumours (Deluxe Edition)", "Rumours")]
    [InlineData("Pure Guitar Moods, CD 3", "Pure Guitar Moods")]
    [InlineData("J to tha L\u2010O!: The Remixes", "J to tha L-O!: The Remixes")]
    [InlineData("God\u2019s Great Banana Skin", "God's Great Banana Skin")]
    [InlineData("1 (Remastered)", "1")]
    [InlineData("(What's the Story) Morning Glory?", "(What's the Story) Morning Glory?")]
    [InlineData("(Special Edition)", "(Special Edition)")]
    [InlineData("Compact Disc 2", "Compact Disc 2")]
    public void CleanTitle_DropsDiscAndEdition(string title, string expected) => Assert.Equal(expected, MusicGuess.CleanTitle(title));

    [Fact]
    public void From_ABonusDiscEditionDoesNotMakeItASet() =>
        Assert.Equal(new MusicGuess("The Best of The Doors", "The Doors", 0, 0), MusicGuess.From(new[] { M("The Best of The Doors"), M("The Best of The Doors", 1, 2) }));

    [Fact]
    public void From_ASetGivesItsDiscNumber()
    {
        Assert.Equal(new MusicGuess("Complete French", "", 2, 8), MusicGuess.From(new[] { M("Complete French (disc 2)", 2, 8, artist: "[unknown]") }));
        Assert.Equal(new MusicGuess("Set", "The Doors", 2, 0), MusicGuess.From(new[] { M("Set", 2, 2), M("Set", 2, 3) }));
    }

    [Fact]
    public void From_TrackLengthsAlone_AreNoGuess()
    {
        Assert.Null(MusicGuess.From(new[] { M("One", exact: false) }));
        Assert.Equal("Two", MusicGuess.From(new[] { M("One", exact: false), M("Two") })!.Title);
        Assert.Null(MusicGuess.From(Array.Empty<MusicMatch>()));
    }
}

public class MusicLookupTests
{
    private const string Set = """
        {"releases":[{"title":"Complete French","date":"2010-05-28","artist-credit":[{"name":"Teach","joinphrase":" & "},{"name":"Yourself"}],
        "media":[{"position":1,"track-count":40,"discs":[{"id":"other"}]},{"position":2,"track-count":3,"discs":[{"id":"@ID"}]}]},
        {"title":"By length","media":[{"position":1,"track-count":9},{"position":2,"track-count":3}]},{"title":""}]}
        """;
    private static readonly CdToc Disc = new(1, 45150, new[] { 150, 15150, 30150 });

    [Fact]
    public async Task ByDisc_GivesTheFirstAndLastTrackOfThisDisc()
    {
        var set = """{"releases":[{"title":"French","media":[{"position":1,"track-count":1,"tracks":[{"title":"Other"}]},{"position":2,"track-count":3,"discs":[{"id":"@ID"}],"tracks":[{"title":"Hello"},{"title":"Middle"},{"title":"Goodbye"}]}]}]}""";
        var match = (await new MusicLookup((_, _) => Task.FromResult<string?>(set.Replace("@ID", Disc.DiscId)), TimeSpan.Zero).ByDiscAsync(Disc)).Found.Single();
        Assert.Equal(string.Join(Environment.NewLine, "3 tracks, 10:00. French, disc 2 of 2", "First: Hello", "Last: Goodbye"), MusicMatch.Contents(3, "10:00", match));
        Assert.Equal("1 track, 4:00", MusicMatch.Contents(1, "4:00", null));
    }

    [Fact]
    public async Task ByDisc_SaysWhichDiscOfTheSetItIs()
    {
        string? asked = null;
        var search = await new MusicLookup((url, _) => { asked = url; return Task.FromResult<string?>(Set.Replace("@ID", Disc.DiscId)); }, TimeSpan.Zero).ByDiscAsync(Disc);
        Assert.Contains($"/discid/{Disc.DiscId}?toc=1+3+45150+150+15150+30150", asked);
        Assert.Equal(new MusicMatch("Complete French", "Teach & Yourself", "2010", 2, 2, 43, "MusicBrainz") { Exact = true }, search.Found[0] with { TrackNames = Array.Empty<string>() });
        Assert.Equal(("By length", 2), (search.Found[1].Title, search.Found[1].Disc));
        Assert.Equal(2, search.Found.Count);
        Assert.Equal("Complete French - Teach & Yourself (2010), disc 2 of 2, 43 tracks  [MusicBrainz]", search.Found[0].ToString());
    }

    [Fact]
    public async Task Search_CarriesOnWithoutABusyMusicBrainz()
    {
        var tries = 0;
        var lookup = new MusicLookup((url, _) => url.Contains("musicbrainz") && ++tries > 0 ? Task.FromException<string?>(new HttpRequestException("503"))
            : Task.FromResult<string?>(url.Contains("openlibrary") ? """{"docs":[{"title":"Complete French","author_name":["Gaelle Graham"],"first_publish_year":2010}]}"""
                : """{"results":[{"wrapperType":"audiobook","collectionName":"Rush-Hour French (Unabridged)","artistName":"Elisabeth Smith","trackCount":1,"releaseDate":"2011-11-29T08:00:00Z"}]}"""), TimeSpan.Zero);
        var search = await lookup.SearchAsync("complete french", "", audiobook: true);
        Assert.Equal(3, tries);
        Assert.Equal(new[] { "MusicBrainz" }, search.Unreachable);
        Assert.Equal(new[] { "Complete French - Gaelle Graham (2010)  [Open Library]", "Rush-Hour French - Elisabeth Smith (2011)  [Apple]" }, search.Found.Select(f => f.ToString()));
    }

    [Fact]
    public async Task Search_Music_LeavesBooksOut_AndEscapesSigns()
    {
        var urls = new List<string>();
        var search = await new MusicLookup((url, _) => { lock (urls) urls.Add(url); return Task.FromResult<string?>("not json"); }, TimeSpan.Zero).SearchAsync("Help!", "AC/DC", audiobook: false);
        Assert.Empty(search.Found);
        Assert.Empty(search.Unreachable);
        Assert.DoesNotContain(urls, u => u.Contains("openlibrary"));
        Assert.Contains(urls, u => Uri.UnescapeDataString(u).Contains(@"query=release:(Help\!) AND artist:(AC\/DC)"));
        Assert.Empty((await new MusicLookup((_, _) => throw new InvalidOperationException(), TimeSpan.Zero).SearchAsync(" ", "", true)).Found);
    }
}

public sealed class SeriesExtrasTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "ripdisc-extras-" + Guid.NewGuid().ToString("N"));
    private readonly string _folder;
    private const string Title = "Chappelle's Show (2003)";

    // As it was on 2026-12-29: an extras disc ripped to Season 0 kept the disc's own names
    public SeriesExtrasTests()
    {
        _folder = Directory.CreateDirectory(Path.Combine(_root, "Series", Title + " [imdbid-tt0353049]", "Season 0")).FullName;
        foreach (var name in new[] { "A1_t00", "B1_t01", "S02-D1-Extra01" })
            File.WriteAllText(Path.Combine(_folder, $"{Title}-{name}.mp4"), name);
        foreach (var disc in new[] { "Disc1", "Disc2" })
            Directory.CreateDirectory(Path.Combine(_root, "Series", Title + " [imdbid-tt0353049]", "Season 2", disc));
    }

    public void Dispose() => Directory.Delete(_root, true);

    [Fact]
    public void FindsTheUnnamedOnes_AndGuessesTheSeasonAndDisc()
    {
        Assert.True(SeriesExtras.IsExtrasFolder(_folder));
        Assert.False(SeriesExtras.IsExtrasFolder(@"F:\Series\Fargo\Season 1"));
        Assert.Equal(new[] { $"{Title}-A1_t00.mp4", $"{Title}-B1_t01.mp4" }, SeriesExtras.Unnamed(_folder));
        Assert.Equal((2, 3), SeriesExtras.Guess(_folder));
    }

    [Fact]
    public void Plan_NumbersOnFromThoseThere()
    {
        var plan = SeriesExtras.Plan(_folder, 2, 1, new[] { ($"{Title}-A1_t00.mp4", " Bloopers: part 1/2 "), ($"{Title}-B1_t01.mp4", "") });
        Assert.Equal(new[] { $"{Title}-S02-D1-Extra02-Bloopers part 1 2.mp4", $"{Title}-S02-D1-Extra03.mp4" }, plan.Select(p => p.NewName));
        Assert.StartsWith($"{Title}-S00-Extra01", SeriesExtras.Plan(_folder, 0, 0, new[] { ("a.mp4", "") })[0].NewName);
        Assert.Equal(50, SeriesExtras.Label(new string('x', 80)).Length);
    }

    [Fact]
    public void Apply_Renames_AndTheRealUndoScriptPutsThemBack()
    {
        var before = Directory.GetFiles(_folder).ToDictionary(f => Path.GetFileName(f), File.ReadAllText);
        // Twice, so the second is added to the first one's undo list
        foreach (var (name, label) in new[] { ("A1_t00", "Café \"live\""), ("B1_t01", "") })
            Assert.Empty(SeriesExtras.Apply(_folder, SeriesExtras.Plan(_folder, 2, 3, new[] { ($"{Title}-{name}.mp4", label) })));
        Assert.Equal("A1_t00", File.ReadAllText(Path.Combine(_folder, $"{Title}-S02-D3-Extra01-Café live.mp4")));
        Assert.Equal("B1_t01", File.ReadAllText(Path.Combine(_folder, $"{Title}-S02-D3-Extra02.mp4")));
        Assert.Empty(SeriesExtras.Unnamed(_folder));

        var start = new System.Diagnostics.ProcessStartInfo("powershell.exe") { UseShellExecute = false, CreateNoWindow = true };
        foreach (var a in new[] { "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", Path.Combine(_folder, "undo-rename.ps1") })
            start.ArgumentList.Add(a);
        start.Environment.Remove("PSModulePath");
        using (var undo = System.Diagnostics.Process.Start(start)!)
            undo.WaitForExit();
        Assert.Equal(before, Directory.GetFiles(_folder, "*.mp4").ToDictionary(f => Path.GetFileName(f), File.ReadAllText));
    }

    [Fact]
    public void Apply_NeverOverwrites()
    {
        var plan = new[] { new ExtraRename($"{Title}-A1_t00.mp4", "", $"{Title}-S02-D1-Extra01.mp4") };
        Assert.Single(SeriesExtras.Apply(_folder, plan));
        Assert.Equal("S02-D1-Extra01", File.ReadAllText(Path.Combine(_folder, $"{Title}-S02-D1-Extra01.mp4")));
        Assert.True(File.Exists(Path.Combine(_folder, $"{Title}-A1_t00.mp4")));
    }

    [Theory]
    [InlineData("flac", 0, "flac")]
    [InlineData("mp3", 192, "mp3@192")]
    [InlineData("flac,mp3", 320, "flac,mp3@320")]
    public void FormatKey_ReadsBack(string format, int quality, string key)
    {
        Assert.Equal(key, RipAudioOptions.FormatKey(format, quality));
        Assert.Equal((format, quality), RipAudioOptions.ReadFormatKey(key));
    }
}
