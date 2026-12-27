using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>
/// How a film's own files are named for the media server (config "libraryStyle", the same
/// setting as Load-Config.ps1). Jellyfin, the original naming: "Film (1970)-Feature.mp4",
/// extras in "extras". Plex: "Film (1970).mp4", Blu-ray "Film (1970) - BluRay.mp4", extras in
/// "Other" (Plex does not know "extras" or "-Feature"; Jellyfin reads "Other" too).
/// </summary>
public static class LibraryNaming
{
    public const string Jellyfin = "jellyfin";
    public const string Plex = "plex";

    public static bool IsPlex(string style) => string.Equals(style, Plex, StringComparison.OrdinalIgnoreCase);

    /// <summary>The style picked for this rip, else the config's default.</summary>
    public static bool IsPlex(RipOptions options, RipConfig config) =>
        string.IsNullOrEmpty(options.LibraryStyle) ? config.PlexStyle : IsPlex(options.LibraryStyle);

    public static string ExtrasFolder(bool plex) => plex ? "Other" : "extras";

    public static string FeatureSuffix(bool plex, bool bluray) =>
        plex ? (bluray ? " - BluRay" : "") : (bluray ? "-Feature-BluRay" : "-Feature");

    /// <summary>Whether a file is a film's main file (either version, or a part) in its folder.</summary>
    public static bool IsMainFile(string fileName, string folderName, bool plex)
    {
        if (!plex)
            return Regex.IsMatch(fileName, @"-Feature(-BluRay)?\.[^.]+$|-Part \d+\.[^.]+$");
        var stem = Path.GetFileNameWithoutExtension(fileName);
        return Regex.IsMatch(stem, "^" + Regex.Escape(folderName) + @"( - BluRay| - pt\d+)?$", RegexOptions.IgnoreCase);
    }
}
