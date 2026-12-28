using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>The disc of a series that probably comes next, and the other likely answer.</summary>
/// <param name="Season">Null for a series kept without season folders.</param>
/// <param name="Found">What the guess is based on: "season 1 has discs 1-2".</param>
public sealed record DiscGuess(int? Season, int Disc, string Found, int? OtherSeason = null, int OtherDisc = 0);

/// <summary>Looks at what there is of a series already, to guess which disc is next.</summary>
public static class SeriesProgress
{
    /// <summary>Key for a series without season folders.</summary>
    public const int NoSeason = -1;

    private static readonly Regex SeasonName = new(@"^(?:season|series)\s*(\d{1,2})$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    // As the rename script reads them: "Disc1", "Disc 2", "Title-Disc 3"
    private static readonly Regex DiscName = new(@"(?:^|[\s\-_.])disc\s*(\d{1,2})$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <summary>
    /// Each season's discs: finished (in the library), being ripped (in the working folder) or
    /// waiting in the queue. A season with files but no disc folders has none.
    /// </summary>
    /// <param name="seriesFolder">The series' folder in the library, when it is not just the title.</param>
    /// <param name="workRoot">The folder for temporary files, when it is not the config's.</param>
    public static IReadOnlyDictionary<int, SortedSet<int>> Find(string title, string output, bool bluray, RipConfig config, string? seriesFolder = null, string? workRoot = null)
    {
        var seasons = new Dictionary<int, SortedSet<int>>();
        if (string.IsNullOrWhiteSpace(title) || title.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            return seasons;
        SortedSet<int> Season(int number) => seasons.TryGetValue(number, out var discs) ? discs : seasons[number] = new SortedSet<int>();

        var library = Path.Combine(OutputLocation.LibraryFolder(OutputLocation.Normalize(output), series: true, bluray), string.IsNullOrEmpty(seriesFolder) ? title : seriesFolder);
        var work = Path.Combine(string.IsNullOrWhiteSpace(workRoot) ? config.TempRoot : workRoot, title);
        foreach (var root in new[] { library, work })
            foreach (var folder in Folders(root))
                if (SeasonName.Match(Path.GetFileName(folder)) is { Success: true } m && Number(m) is > 0 and var number)
                {
                    var discs = Discs(folder).ToList();
                    if (discs.Count > 0)
                        Season(number).UnionWith(discs);
                    else if (root == library && HasFiles(folder))
                        Season(number);
                }
        try
        {
            foreach (var job in new RipQueue(config.QueueFilePath).Read())
                if (job.Series && !job.SpecialsSeason && job.Title.Equals(title, StringComparison.OrdinalIgnoreCase))
                    Season(job.Season > 0 ? job.Season : NoSeason).Add(job.Disc);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidOperationException or System.Text.Json.JsonException) { }

        // Only the library: older versions kept a season's discs straight in the working folder too
        if (seasons.Keys.All(s => s == NoSeason) && Discs(library).ToList() is { Count: > 0 } loose)
            Season(NoSeason).UnionWith(loose);
        return seasons;
    }

    /// <summary>
    /// The next disc: of the newest season, or disc 1 of the season after when that one looks
    /// complete. Complete is as many discs as the season before it; for a first season, two
    /// discs, or files with no disc folders. Season or disc numbers on the disc's own label
    /// (0 = none) always win. Null when there is nothing to go on.
    /// </summary>
    public static DiscGuess? Next(IReadOnlyDictionary<int, SortedSet<int>> seasons, int labelSeason = 0, int labelDisc = 0)
    {
        if (seasons.Count == 0 || (labelSeason > 0 && labelDisc > 0))
            return null;
        var last = seasons.Keys.Max();
        if (last == NoSeason)
            return labelSeason > 0 || labelDisc > 0 ? null
                : new DiscGuess(null, seasons[last].Max + 1, $"you have {Describe(seasons[last])}");

        if (labelSeason > 0)
            return seasons.TryGetValue(labelSeason, out var known) && known.Count > 0
                ? new DiscGuess(labelSeason, known.Max + 1, $"season {labelSeason} has {Describe(known)}") : null;

        var have = seasons[last];
        var found = $"season {last} " + (have.Count > 0 ? $"has {Describe(have)}" : "is there");
        if (labelDisc > 0)
            return new DiscGuess(have.Count == 0 || have.Contains(labelDisc) ? last + 1 : last, labelDisc, found);
        if (have.Count == 0)
            return new DiscGuess(last + 1, 1, found);

        var before = seasons.Where(s => s.Key < last && s.Value.Count > 0).OrderBy(s => s.Key).Select(s => s.Value.Max).LastOrDefault();
        var complete = before > 0 ? have.Max >= before : have.Max == 2;
        return complete
            ? new DiscGuess(last + 1, 1, found, last, have.Max + 1)
            : new DiscGuess(last, have.Max + 1, found, last + 1, 1);
    }

    private static string Describe(SortedSet<int> discs) =>
        discs.Count == 1 ? $"disc {discs.Min}"
        : discs.Max - discs.Min == discs.Count - 1 ? $"discs {discs.Min}-{discs.Max}"
        : $"discs {string.Join(", ", discs)}";

    private static int Number(Match match) => int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);

    private static IEnumerable<int> Discs(string folder) =>
        Folders(folder).Select(f => (Path: f, Match: DiscName.Match(Path.GetFileName(f))))
            .Where(d => d.Match.Success && Number(d.Match) > 0 && HasFiles(d.Path)).Select(d => Number(d.Match));

    private static string[] Folders(string folder)
    {
        try { return Directory.Exists(folder) ? Directory.GetDirectories(folder) : Array.Empty<string>(); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return Array.Empty<string>(); }
    }

    private static bool HasFiles(string folder)
    {
        try { return Directory.EnumerateFiles(folder).Any(); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
    }
}
