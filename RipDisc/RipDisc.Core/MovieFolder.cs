using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>
/// A film's folder name, "Title" or "Title (Year)": the same rules as Get-MediaFolderName,
/// Get-TitleYear and Find-ExistingMediaFolder in Load-Config.ps1.
/// </summary>
public static class MovieFolder
{
    /// <summary>The library folder on the output drive that films of this kind go in.</summary>
    public static string Library(bool bluray) => bluray ? "Bluray" : "DVDs";

    public static bool IsYear(string? year) => Regex.IsMatch(year ?? "", @"^(18|19|20)\d{2}\z");

    /// <summary>The year already in a title ("Musica Surfica (2008)"), or "".</summary>
    public static string YearInTitle(string title) => Regex.Match(title, @"\(((?:18|19|20)\d{2})\)").Groups[1].Value;

    // " [imdbid-tt0071075]" (Jellyfin) or " {imdb-tt0071075}" (Plex); also TMDb's and TVDB's
    private const string IdPattern = @" (?:\[(?:imdb|tmdb|tvdb)id-\w+\]|\{(?:imdb|tmdb|tvdb)-\w+\})";

    /// <summary>The IMDb id as the media server reads it in a folder name; empty without one.</summary>
    public static string IdTag(string? imdbId, bool plex) =>
        !Regex.IsMatch(imdbId ?? "", @"^tt\d+\z") ? "" : plex ? $"{{imdb-{imdbId}}}" : $"[imdbid-{imdbId}]";

    /// <summary>The folder's name without an id at the end, for the names of the files in it.</summary>
    public static string WithoutId(string folder) => Regex.Replace(folder, IdPattern + "$", "", RegexOptions.IgnoreCase);

    /// <summary>
    /// The folder for a title as the user entered it, and the one it is in already under another
    /// name, if any. With no year or id entered, the one there is simply used.
    /// </summary>
    /// <param name="addYear">False: the year is known but stays out of a new folder's name. It still
    /// tells a folder of another year apart, which may be another film.</param>
    public static (string Folder, string? Other) Choose(string parentDir, string title, string year, string imdbId, bool plex, bool series, bool addYear = true)
    {
        var tag = IdTag(imdbId, plex);
        var wanted = Name(title, addYear ? year : "") + (tag.Length > 0 ? " " + tag : "");
        if (Directory.Exists(Path.Combine(parentDir, wanted)))
            return (wanted, null);
        // A film of the same name without a year may be another film; a series hardly ever is
        var other = FindExisting(parentDir, title, year, orNoYear: series || !addYear);
        if (other == null)
            return (wanted, null);
        var onlyAnIdMore = WithoutId(other).Equals(wanted, StringComparison.OrdinalIgnoreCase);
        if (!addYear && (tag.Length == 0 || other.EndsWith(" " + tag, StringComparison.OrdinalIgnoreCase)))
            return (other, null); // it has only the year, or an id, more than was asked for
        return tag.Length == 0 && (!IsYear(year) || onlyAnIdMore) ? (other, null) : (wanted, other);
    }

    public static string Name(string title, string? year)
    {
        if (!IsYear(year))
            return title;
        var endsWithYear = Regex.IsMatch(title, @" \(\d{4}\)$");
        if (!endsWithYear && title.Contains($"({year})"))
            return title;
        return $"{Regex.Replace(title, @" \(\d{4}\)$", "")} ({year})";
    }

    /// <summary>
    /// The one folder already there for this title, with or without a year, so a second disc
    /// lands beside the first. Null when there is none, or several films share the name.
    /// </summary>
    /// <param name="year">Only folders with this year, when given; an IMDb or other id after it is fine.</param>
    /// <param name="orNoYear">With a year given, also a folder that has none.</param>
    public static string? FindExisting(string parentDir, string title, string year = "", bool orNoYear = false)
    {
        try
        {
            var years = IsYear(year) && YearInTitle(title).Length == 0 ? $@"( \({year}\)){(orNoYear ? "?" : "")}" : @"( \(\d{4}\))?";
            var pattern = new Regex("^" + Regex.Escape(title) + years + "(" + IdPattern + ")?$", RegexOptions.IgnoreCase);
            var hits = Directory.EnumerateDirectories(parentDir).Select(d => Path.GetFileName(d)).Where(n => pattern.IsMatch(n)).Take(2).ToList();
            return hits.Count == 1 ? hits[0] : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return null; }
    }
}
