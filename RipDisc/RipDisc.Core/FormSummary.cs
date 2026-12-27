namespace RipDisc.Core;

/// <summary>What a closed box of the Windows app's form says beside its heading.</summary>
public static class FormSummary
{
    public static string Title(string title, string year, bool series, int? season, int disc)
    {
        title = title.Trim();
        if (title.Length == 0)
            return "No title yet";
        if (year.Trim().Length > 0)
            title += $" ({year.Trim()})";
        // The numbers first: a long title is what gets cut off
        return series ? $"{(season is { } s ? $"S{s} " : "")}D{disc}, {title}"
            : disc > 1 ? $"Disc {disc}, {title}" : title;
    }

    public static string SaveTo(string place, bool plex, EncodeQuality quality, bool bluray, bool queue)
    {
        var parts = new List<string> { place.Length > 0 ? place : "No drive picked", quality.ShortName };
        if (bluray)
            parts.Add("Blu-ray");
        if (queue)
            parts.Add("encode later");
        parts.Add(plex ? "Plex" : "Jellyfin");
        return string.Join(", ", parts);
    }
}
