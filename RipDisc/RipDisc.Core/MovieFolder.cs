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
    public static string? FindExisting(string parentDir, string title)
    {
        try
        {
            var pattern = new Regex("^" + Regex.Escape(title) + @"( \(\d{4}\))?$", RegexOptions.IgnoreCase);
            var hits = Directory.EnumerateDirectories(parentDir).Select(d => Path.GetFileName(d)).Where(n => pattern.IsMatch(n)).Take(2).ToList();
            return hits.Count == 1 ? hits[0] : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return null; }
    }
}
