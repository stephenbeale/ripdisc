using System.Net;
using System.Text.Json;

namespace RipDisc.Core;

/// <summary>An album, audiobook or course that was found.</summary>
/// <param name="Disc">Which disc of the set the CD in the drive is; 0 when not known.</param>
/// <param name="Discs">How many discs it has; 0 when not known.</param>
public sealed record MusicMatch(string Title, string Artist, string Year, int Disc, int Discs, int Tracks, string Source)
{
    /// <summary>The names of the first and last track of the CD in the drive; empty when not known.</summary>
    public string FirstTrack { get; init; } = "";
    public string LastTrack { get; init; } = "";
    /// <summary>The CD's own ID is listed for this album. False: only its track lengths look alike.</summary>
    public bool Exact { get; init; }
    /// <summary>MusicBrainz's ID of the album, and the names of all tracks of the CD in the drive.</summary>
    public string ReleaseId { get; init; } = "";
    public IReadOnlyList<string> TrackNames { get; init; } = Array.Empty<string>();

    /// <summary>What a CD holds, for the Music tab: "47 tracks, 1:02:10. Complete French, disc 2 of 2", then its first and last track.</summary>
    /// <param name="match">Null: not known by name.</param>
    public static string Contents(int tracks, string length, MusicMatch? match)
    {
        var lines = new List<string> { $"{tracks} {(tracks == 1 ? "track" : "tracks")}, {length}" + (match == null ? "" : $". {(match.Exact ? "" : "Perhaps ")}{match.Title}{(match.Disc > 0 && match.Discs > 1 ? $", disc {match.Disc} of {match.Discs}" : "")}") };
        if (match is { FirstTrack.Length: > 0 })
            lines.Add($"First: {match.FirstTrack}");
        if (match is { LastTrack.Length: > 0 } && tracks > 1)
            lines.Add($"Last: {match.LastTrack}");
        return string.Join(Environment.NewLine, lines);
    }

    public override string ToString() =>
        Title + (Artist.Length > 0 ? $" - {Artist}" : "") + (Year.Length > 0 ? $" ({Year})" : "") +
        (Disc > 0 && Discs > 1 ? $", disc {Disc} of {Discs}" : Discs > 1 ? $", {Discs} discs" : "") +
        (Tracks > 0 ? $", {Tracks} tracks" : "") + $"  [{Source}]";
}

/// <param name="Unreachable">Services that gave no answer, for the message.</param>
public sealed record MusicSearch(IReadOnlyList<MusicMatch> Found, IReadOnlyList<string> Unreachable);

/// <summary>
/// Looks up albums, audiobooks and courses, by name or by the disc itself. MusicBrainz first; then
/// Open Library for books and Apple's catalogue for both. None needs a key, an account or an email.
/// </summary>
public class MusicLookup
{
    private static readonly HttpClient Http = MakeClient();
    private readonly Func<string, CancellationToken, Task<string?>> _fetch;
    private readonly TimeSpan _pause;

    public MusicLookup() : this(GetAsync, TimeSpan.FromSeconds(1.5)) { }

    /// <param name="fetch">The page, or null for "not found" (404).</param>
    internal MusicLookup(Func<string, CancellationToken, Task<string?>> fetch, TimeSpan pause) => (_fetch, _pause) = (fetch, pause);

    private static HttpClient MakeClient()
    {
        var client = new HttpClient { Timeout = TimeSpan.FromSeconds(12) };
        client.DefaultRequestHeaders.UserAgent.ParseAdd("RipDisc/1.1"); // MusicBrainz refuses requests without a name
        client.DefaultRequestHeaders.Accept.ParseAdd("application/json");
        return client;
    }

    private static async Task<string?> GetAsync(string url, CancellationToken token)
    {
        using var answer = await Http.GetAsync(url, token);
        if (answer.StatusCode == HttpStatusCode.NotFound)
            return null;
        answer.EnsureSuccessStatusCode();
        return await answer.Content.ReadAsStringAsync(token);
    }

    /// <summary>Albums with this disc in them: by its ID, or else by its track lengths.</summary>
    public async Task<MusicSearch> ByDiscAsync(CdToc toc, CancellationToken token = default)
    {
        var id = toc.DiscId;
        var (json, reached) = await MusicBrainzAsync($"https://musicbrainz.org/ws/2/discid/{id}?toc={toc.Query}&inc=artist-credits+recordings&cdstubs=no&fmt=json", token);
        return new(Parsed(json, d => FromMusicBrainz(d, id, toc.Tracks)).OrderByDescending(m => m.Exact).ToList(), reached ? Array.Empty<string>() : new[] { "MusicBrainz" });
    }

    public async Task<MusicSearch> SearchAsync(string title, string artist, bool audiobook, CancellationToken token = default)
    {
        (title, artist) = (title.Trim(), artist.Trim());
        if (title.Length == 0 && artist.Length == 0)
            return new(Array.Empty<MusicMatch>(), Array.Empty<string>());
        var query = string.Join(" AND ", new[] { ("release", title), ("artist", artist) }.Where(p => p.Item2.Length > 0).Select(p => $"{p.Item1}:({Lucene(p.Item2)})"));
        var words = $"{title} {artist}".Trim();
        var musicBrainz = MusicBrainzAsync($"https://musicbrainz.org/ws/2/release?query={Uri.EscapeDataString(query)}&limit=25&fmt=json", token);
        var apple = OnceAsync($"https://itunes.apple.com/search?term={Uri.EscapeDataString(words)}&limit=10&{(audiobook ? "media=audiobook" : "media=music&entity=album")}", token);
        var books = audiobook && title.Length > 0
            ? OnceAsync($"https://openlibrary.org/search.json?title={Uri.EscapeDataString(title)}{(artist.Length > 0 ? $"&author={Uri.EscapeDataString(artist)}" : "")}&fields=title,author_name,first_publish_year&limit=10", token)
            : Task.FromResult<(string?, bool)>((null, true));

        var (mb, mbReached) = await musicBrainz;
        var (ol, olReached) = await books;
        var (it, itReached) = await apple;
        var found = Parsed(mb, d => FromMusicBrainz(d, null, 0)).Concat(Parsed(ol, FromOpenLibrary)).Concat(Parsed(it, FromApple))
            .DistinctBy(m => (m.Title.ToLowerInvariant(), m.Artist.ToLowerInvariant(), m.Discs, m.Tracks)).Take(30).ToList();
        var silent = new[] { ("MusicBrainz", mbReached), ("Open Library", olReached), ("Apple", itReached) }.Where(s => !s.Item2).Select(s => s.Item1).ToList();
        return new(found, silent);
    }

    // It often says "busy" once and answers the next time
    private async Task<(string? Json, bool Reached)> MusicBrainzAsync(string url, CancellationToken token)
    {
        for (var attempt = 1; ; attempt++)
        {
            var result = await OnceAsync(url, token);
            if (result.Reached || attempt == 3)
                return result;
            await Task.Delay(_pause * attempt, token);
        }
    }

    private async Task<(string? Json, bool Reached)> OnceAsync(string url, CancellationToken token)
    {
        try { return (await _fetch(url, token), true); }
        catch (Exception ex) when (ex is HttpRequestException || (ex is OperationCanceledException && !token.IsCancellationRequested)) { return (null, false); }
    }

    // Lucene's own signs would be read as commands
    private static string Lucene(string words) => System.Text.RegularExpressions.Regex.Replace(words, @"([+\-!(){}\[\]^""~*?:\\/&|])", @"\$1");

    private static IReadOnlyList<MusicMatch> Parsed(string? json, Func<JsonElement, IEnumerable<MusicMatch>> read)
    {
        if (json == null)
            return Array.Empty<MusicMatch>();
        try
        {
            using var doc = JsonDocument.Parse(json);
            return read(doc.RootElement).Where(m => m.Title.Length > 0).DistinctBy(m => m with { Year = "", ReleaseId = "", TrackNames = Array.Empty<string>() }).ToList();
        }
        catch (JsonException) { return Array.Empty<MusicMatch>(); }
    }

    private static IEnumerable<MusicMatch> FromMusicBrainz(JsonElement root, string? discId, int tracks)
    {
        foreach (var release in Items(root, "releases"))
        {
            var artist = string.Concat(Items(release, "artist-credit").Select(a => Text(a, "name") + Text(a, "joinphrase")));
            var media = Items(release, "media").ToList();
            var disc = 0;
            var names = new List<string>();
            var exact = false;
            if (discId != null)
            {
                var mine = media.FindIndex(m => Items(m, "discs").Any(d => Text(d, "id") == discId));
                exact = mine >= 0;
                if (mine < 0 && media.Count(m => Number(m, "track-count") == tracks) == 1)
                    mine = media.FindIndex(m => Number(m, "track-count") == tracks);
                if (mine >= 0)
                {
                    disc = Number(media[mine], "position") is > 0 and var at ? at : mine + 1;
                    names = Items(media[mine], "tracks").Select(t => Text(t, "title")).ToList();
                }
            }
            yield return new MusicMatch(Text(release, "title"), artist, Year(Text(release, "date")), disc, media.Count, media.Sum(m => Number(m, "track-count")), "MusicBrainz")
                { FirstTrack = names.FirstOrDefault() ?? "", LastTrack = names.LastOrDefault() ?? "", Exact = exact, ReleaseId = Text(release, "id"), TrackNames = names };
        }
    }

    private static IEnumerable<MusicMatch> FromOpenLibrary(JsonElement root) => Items(root, "docs").Select(b => new MusicMatch(Text(b, "title"),
        b.TryGetProperty("author_name", out var who) && who.ValueKind == JsonValueKind.Array && who.GetArrayLength() > 0 ? who[0].GetString() ?? "" : "",
        Number(b, "first_publish_year") is > 0 and var y ? y.ToString() : "", 0, 0, 0, "Open Library"));

    private static IEnumerable<MusicMatch> FromApple(JsonElement root) => Items(root, "results").Select(a => new MusicMatch(
        Text(a, "collectionName").Replace(" (Unabridged)", ""), Text(a, "artistName"), Year(Text(a, "releaseDate")), 0, 0,
        Text(a, "wrapperType") == "audiobook" ? 0 : Number(a, "trackCount"), "Apple"));

    private static IEnumerable<JsonElement> Items(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var list) && list.ValueKind == JsonValueKind.Array ? list.EnumerateArray().Where(i => i.ValueKind == JsonValueKind.Object) : Array.Empty<JsonElement>();

    private static string Text(JsonElement e, string name) => e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString()! : "";

    private static int Number(JsonElement e, string name) => e.TryGetProperty(name, out var v) && v.TryGetInt32Safe(out var n) ? n : 0;

    private static string Year(string date) => date.Length >= 4 && date[..4].All(char.IsAsciiDigit) ? date[..4] : "";
}
