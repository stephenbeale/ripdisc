using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>Makes a typed title safe to use as a folder and file name.</summary>
public static class FolderName
{
    private static readonly Regex Illegal = new(@"[<>:""/\\|?*\x00-\x1F]", RegexOptions.Compiled);

    /// <summary>True when the title can be used as a folder name as it is.</summary>
    public static bool IsSafe(string title) => Clean(title) == title;

    /// <summary>
    /// Drops characters a folder name cannot hold ("AC/DC: Live" becomes "AC DC Live"),
    /// collapses spaces, and trims trailing dots and spaces (Windows drops them from folder
    /// names, so "W." would be created as "W"). Returns "" when nothing usable is left.
    /// </summary>
    public static string Clean(string title)
    {
        var cleaned = Illegal.Replace(title ?? "", " ");
        cleaned = Regex.Replace(cleaned, @"\s+", " ").Trim();
        return cleaned.TrimEnd('.', ' ');
    }
}
