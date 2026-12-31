using System.Text.Json;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>One suggested title. <see cref="Year"/> is empty when IMDb has none.</summary>
public sealed record TitleCandidate(string Title, string Year, bool IsSeries, bool IsFeatureFilm, string ImdbId)
{
    /// <summary>A small picture of the poster, or empty.</summary>
    public string PosterUrl { get; init; } = "";

    /// <summary>"Film", "TV series", "Short film"... Empty when IMDb does not say.</summary>
    public string Kind { get; init; } = "";

    /// <summary>The two best known people in it, "Eddie Murphy, Martin Lawrence"; may be empty.</summary>
    public string Actors { get; init; } = "";

    /// <summary>The years a series ran, "1999-2001"; empty for a film.</summary>
    public string Years { get; init; } = "";

    /// <summary>What tells titles of the same name apart: "TV series, 1999-2001, with Jane Doe".</summary>
    public string Details => string.Join(", ", new[] { Kind, Years, Actors.Length > 0 ? $"with {Actors}" : "" }.Where(p => p.Length > 0));

    /// <summary>The title on its own, with no year or IMDb id.</summary>
    public static TitleCandidate Plain(string title) => new(title, "", false, false, "");

    public override string ToString() =>
        Title + (Year.Length > 0 ? $" ({Year})" : "") + (ImdbId.Length > 0 ? $" [{ImdbId}]" : "");
}

/// <summary>
/// Title and year suggestions from IMDb's search-box feed, the source rip-disc.ps1 uses
/// (Get-ImdbTitleCandidates). No key needed, but unofficial: any failure means no suggestions.
/// </summary>
public class TitleLookup
{
    private const int MaxResults = 12;
    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(8) };
    private readonly Func<string, CancellationToken, Task<string>> _fetch;

    public TitleLookup() : this((url, token) => Http.GetStringAsync(url, token)) { }

    internal TitleLookup(Func<string, CancellationToken, Task<string>> fetch) => _fetch = fetch;

    /// <summary>
    /// Suggestions, same-name feature films first. Disc labels have no apostrophes and IMDb
    /// does not match "new years eve" to "New Year's Eve", so without a same-name film the
    /// search is repeated with one put in. IMDb sends only its 8 best known matches, so with a
    /// year ("Life", 1999) that is searched for as well. Throws HttpRequestException when IMDb cannot be reached.
    /// </summary>
    public async Task<IReadOnlyList<TitleCandidate>> SearchAsync(string title, CancellationToken token = default, string year = "")
    {
        var query = Regex.Replace(title.ToLowerInvariant(), @"\s+", " ").Trim();
        if (query.Length == 0)
            return Array.Empty<TitleCandidate>();

        var found = new List<TitleCandidate>();
        var (name, typedYear) = SplitYear(query);
        if (MovieFolder.IsYear(year) && typedYear.Length == 0)
            found.AddRange(await FetchAsync($"{query} {year}", token));
        found.AddRange(await FetchAsync(query, token));
        if (!found.Any(c => IsSameFilm(c, query) || (typedYear.Length > 0 && IsSameFilm(c, name))))
        {
            foreach (var variant in ApostropheVariants(query))
                found.AddRange(await FetchAsync(variant, token));
        }
        // Leftover label codes ("michael collins b 16x9lb pal 1") match nothing: try the leading words
        if (found.Count == 0 && LeadingWords(query) is { } shorter)
            found.AddRange(await FetchAsync(shorter, token));

        return found.DistinctBy(c => c.ImdbId).OrderByDescending(c => Closeness(c, query, year)).Take(MaxResults).ToList();
    }

    /// <summary>
    /// The match to pick for the user: a film of that name (and year, when known), if nothing
    /// else could be meant. Null when a film or series shares the name, or when it is a single
    /// word with no year ("Life"): others are likely then, and IMDb leaves the less known out.
    /// </summary>
    public static TitleCandidate? Sure(IReadOnlyList<TitleCandidate> found, string title, string year = "")
    {
        var best = found.Where(c => Closeness(c, title, year) >= 2).ToList();
        if (best.Count != 1 || Closeness(best[0], title, year) != 3)
            return null;
        var yearKnown = MovieFolder.IsYear(year) || (SplitYear(title).Year.Length > 0 && !IsSameFilm(best[0], title));
        return yearKnown || Regex.Matches(Regex.Replace(title.Trim(), @"(?i)^the\s+", ""), @"[\p{L}\p{Nd}'\u2019]+").Count > 1 ? best[0] : null;
    }

    // 3: a film of that name and year, 2: something else of that name and year, 1: only the name, 0: neither
    private static int Closeness(TitleCandidate c, string title, string year)
    {
        var (name, typedYear) = SplitYear(title);
        // "Wonder Woman 1984" is a name, "Life 1999" a name and a year
        if (Key(c.Title) == Key(title))
            return MovieFolder.IsYear(year) && c.Year != year ? 1 : c.IsFeatureFilm && c.Year.Length > 0 ? 3 : 2;
        if (typedYear.Length == 0 || Key(c.Title) != Key(name))
            return 0;
        return c.Year != typedYear ? 1 : c.IsFeatureFilm ? 3 : 2;
    }

    private static (string Name, string Year) SplitYear(string title)
    {
        var m = Regex.Match(title.Trim(), @"^(.+?)\s+\(?((?:18|19|20)\d{2})\)?$");
        return m.Success ? (m.Groups[1].Value, m.Groups[2].Value) : (title, "");
    }

    private static string KindOf(string type) => type switch
    {
        "movie" => "Film",
        "tvSeries" => "TV series",
        "tvMiniSeries" => "TV mini-series",
        "tvMovie" => "TV film",
        "tvSpecial" => "TV special",
        "tvShort" => "TV short",
        "short" => "Short film",
        "video" => "Video",
        _ => ""
    };

    /// <summary>
    /// The one the form is about: same name, same kind (film or series) and the same year when
    /// one is given. The first in the list wins. Null when none has a poster.
    /// </summary>
    public static TitleCandidate? WithPoster(IEnumerable<TitleCandidate> candidates, string title, string year, bool series)
    {
        var (name, inTitle) = (Regex.Replace(title, @"\s*\(\d{4}\)\s*$", ""), MovieFolder.YearInTitle(title));
        var wanted = inTitle.Length > 0 ? inTitle : year;
        return Key(name).Length == 0 ? null : candidates.FirstOrDefault(c => c.PosterUrl.Length > 0 && c.IsSeries == series &&
            Key(c.Title) == Key(name) && (wanted.Length == 0 || series || c.Year == wanted));
    }

    /// <summary>The poster's picture file; null when it cannot be had. Never throws for that: it is only decoration.</summary>
    public static async Task<byte[]?> FetchPosterAsync(string url, CancellationToken token = default)
    {
        try { return await Http.GetByteArrayAsync(url, token); }
        catch (Exception ex) when (ex is HttpRequestException or OperationCanceledException or InvalidOperationException) { return null; }
    }

    // IMDb's picture server makes any size asked for in the name; only that server is ever used
    internal static string Thumbnail(string url)
    {
        const string end = "._V1_.jpg";
        return Uri.TryCreate(url, UriKind.Absolute, out var uri) && uri.Scheme == Uri.UriSchemeHttps && uri.Host == "m.media-amazon.com" && url.EndsWith(end, StringComparison.Ordinal)
            ? url[..^end.Length] + "._V1_UX140_.jpg" : "";
    }

    /// <summary>What the Suggested list shows: the title as it is; the best match with its year, with its IMDb id and with both; then the other matches with both.</summary>
    public static IReadOnlyList<TitleCandidate> Choices(string title, IReadOnlyList<TitleCandidate> found)
    {
        var choices = new List<TitleCandidate> { TitleCandidate.Plain(title) };
        if (found.Count > 0 && found[0].Year.Length > 0)
        {
            choices.Add(found[0] with { ImdbId = "" });
            choices.Add(found[0] with { Year = "" });
        }
        choices.AddRange(found);
        return choices;
    }

    /// <summary>A feature film with a year and the same name, ignoring case, punctuation and a leading "the".</summary>
    public static bool IsSameFilm(TitleCandidate candidate, string title) =>
        candidate.IsFeatureFilm && candidate.Year.Length > 0 && Key(candidate.Title) == Key(title);

    private static string Key(string title)
    {
        var words = Regex.Replace(title.ToLowerInvariant().Replace("&", " and "), @"['\u2019]", "");
        words = Regex.Replace(words, @"[^\p{L}\p{Nd}]+", " ").Trim();
        return Regex.Replace(words, @"^the\s+", "").Replace(" ", "");
    }

    private async Task<IReadOnlyList<TitleCandidate>> FetchAsync(string query, CancellationToken token)
    {
        var first = char.IsAsciiLetterOrDigit(query[0]) ? query[0] : 'x';
        var json = await _fetch($"https://v2.sg.media-imdb.com/suggestion/{first}/{Uri.EscapeDataString(query)}.json", token);
        return Parse(json);
    }

    internal static IEnumerable<string> ApostropheVariants(string query)
    {
        var words = query.Split(' ');
        for (int i = 0, made = 0; i < words.Length - 1 && made < 2; i++)
        {
            if (!Regex.IsMatch(words[i], @"^\p{L}{2,}[^\W\d_s]s$"))
                continue;
            made++;
            yield return string.Join(' ', words.Select((w, n) => n == i ? w[..^1] + "'s" : w));
        }
    }

    internal static string? LeadingWords(string query)
    {
        var words = query.Split(' ');
        if (words.Length < 3)
            return null;
        var stop = Array.FindIndex(words, 2, w => Regex.IsMatch(w, @"^[a-z]$|\d"));
        return string.Join(' ', words.Take(stop > 0 ? stop : words.Length - 1));
    }

    private static string Poster(JsonElement hit) =>
        hit.TryGetProperty("i", out var image) && image.ValueKind == JsonValueKind.Object &&
        image.TryGetProperty("imageUrl", out var url) && url.ValueKind == JsonValueKind.String ? Thumbnail(url.GetString()!) : "";

    internal static IReadOnlyList<TitleCandidate> Parse(string json)
    {
        var result = new List<TitleCandidate>();
        try
        {
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.ValueKind != JsonValueKind.Object ||
                !doc.RootElement.TryGetProperty("d", out var hits) || hits.ValueKind != JsonValueKind.Array)
                return result;
            foreach (var hit in hits.EnumerateArray().Where(h => h.ValueKind == JsonValueKind.Object))
            {
                string Text(string name) => hit.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString()! : "";
                var id = Text("id");
                var name = Text("l");
                var type = Text("qid");
                if (!Regex.IsMatch(id, @"^tt\d+$") || name.Length == 0 ||
                    type is "musicVideo" or "videoGame" or "podcastSeries" or "podcastEpisode" or "tvEpisode")
                    continue;
                var year = hit.TryGetProperty("y", out var y) && y.TryGetInt32Safe(out var number) ? number.ToString() : "";
                result.Add(new TitleCandidate(name, year, type is "tvSeries" or "tvMiniSeries", type == "movie", id)
                {
                    PosterUrl = Poster(hit), Kind = KindOf(type), Actors = Text("s"), Years = Text("yr")
                });
            }
        }
        catch (JsonException) { }
        return result;
    }
}

internal static class JsonNumbers
{
    public static bool TryGetInt32Safe(this JsonElement element, out int value)
    {
        value = 0;
        return element.ValueKind == JsonValueKind.Number && element.TryGetInt32(out value);
    }
}
