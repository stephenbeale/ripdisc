using System.Text.Json;

namespace RipDisc.Core;

/// <summary>A title found online, e.g. How Green Was My Valley (1941), Movie, tt0033729.</summary>
public sealed record TitleSuggestion(string Title, string Year, string Kind, string ImdbId, string Cast)
{
    public bool IsTv => Kind.StartsWith("TV series", StringComparison.Ordinal) || Kind.StartsWith("TV mini", StringComparison.Ordinal);

    /// <summary>The folder-safe title with its year: "How Green Was My Valley (1941)".</summary>
    public string FolderTitle => FolderName.Clean(Year.Length > 0 ? $"{Title} ({Year})" : Title);

    public override string ToString() =>
        $"{Title}{(Year.Length > 0 ? $" ({Year})" : "")}{(Kind.Length > 0 ? $"  [{Kind}]" : "")}{(Cast.Length > 0 ? $"  with {Cast}" : "")}";
}

/// <summary>
/// Title suggestions from IMDb's search-box feed (v2.sg.media-imdb.com): no key, gives year,
/// kind, IMDb id and cast. It is unofficial and undocumented, so every failure just means no
/// suggestions. Same rules as rip-disc.ps1 (Get-ImdbTitleCandidates): music videos, games,
/// podcasts and single episodes are dropped, and a search with no hits is tried once more with
/// fewer words ("How Green Valley" from a disc label -> "How Green").
/// </summary>
public static class TitleLookup
{
    private static readonly Dictionary<string, string> Kinds = new()
    {
        ["movie"] = "Movie", ["short"] = "Short", ["tvSeries"] = "TV series", ["tvMiniSeries"] = "TV mini-series",
        ["tvMovie"] = "TV movie", ["tvSpecial"] = "TV special", ["tvShort"] = "TV short", ["video"] = "Direct-to-video"
    };
    private static readonly HashSet<string> Dropped = new() { "musicVideo", "videoGame", "podcastSeries", "podcastEpisode", "tvEpisode" };

    public static string SearchUrl(string query)
    {
        var q = Normalise(query);
        var first = q.Length > 0 && char.IsLetterOrDigit(q[0]) && q[0] < 128 ? q[0] : 'x';
        return $"https://v2.sg.media-imdb.com/suggestion/{first}/{Uri.EscapeDataString(q)}.json";
    }

    public static async Task<IReadOnlyList<TitleSuggestion>> SearchAsync(HttpClient client, string query, int max = 8,
        CancellationToken cancellationToken = default)
    {
        var q = Normalise(query);
        if (q.Length == 0)
            return Array.Empty<TitleSuggestion>();
        var hits = await FetchAsync(client, q, max, cancellationToken);
        if (hits.Count == 0 && ShorterQuery(q) is { } shorter)
            hits = await FetchAsync(client, shorter, max, cancellationToken);
        return hits;
    }

    /// <summary>The leading words, up to the first lone letter or word with a digit (else all but the last), at least two.</summary>
    public static string? ShorterQuery(string query)
    {
        var words = Normalise(query).Split(' ');
        if (words.Length < 3)
            return null;
        var keep = words.Length - 1;
        for (var i = 2; i < words.Length; i++)
        {
            if (words[i].Length == 1 && char.IsLetter(words[i][0]) || words[i].Any(char.IsDigit))
            {
                keep = i;
                break;
            }
        }
        return string.Join(' ', words.Take(keep));
    }

    public static IReadOnlyList<TitleSuggestion> Parse(string json, int max = 8)
    {
        var result = new List<TitleSuggestion>();
        try
        {
            using var doc = JsonDocument.Parse(json);
            if (!doc.RootElement.TryGetProperty("d", out var d) || d.ValueKind != JsonValueKind.Array)
                return result;
            foreach (var e in d.EnumerateArray())
            {
                var id = Str(e, "id");
                var title = Str(e, "l");
                var qid = Str(e, "qid");
                if (!id.StartsWith("tt") || title.Length == 0 || Dropped.Contains(qid))
                    continue;
                var year = e.TryGetProperty("y", out var y) && y.ValueKind == JsonValueKind.Number ? y.GetInt32().ToString() : "";
                var kind = Kinds.TryGetValue(qid, out var k) ? k : Str(e, "q");
                var cast = Str(e, "s");
                if (cast.Length > 60)
                    cast = cast[..57].TrimEnd(' ', ',') + "...";
                result.Add(new TitleSuggestion(title, year, kind, id, cast));
                if (result.Count >= max)
                    break;
            }
        }
        catch (JsonException) { }
        return result;
    }

    private static async Task<IReadOnlyList<TitleSuggestion>> FetchAsync(HttpClient client, string q, int max, CancellationToken token)
    {
        try
        {
            var json = await client.GetStringAsync(SearchUrl(q), token);
            return Parse(json, max);
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException && !token.IsCancellationRequested)
        {
            return Array.Empty<TitleSuggestion>();
        }
    }

    private static string Str(JsonElement e, string name) =>
        e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";

    private static string Normalise(string? query) =>
        string.Join(' ', (query ?? "").ToLowerInvariant().Split(' ', StringSplitOptions.RemoveEmptyEntries));
}
