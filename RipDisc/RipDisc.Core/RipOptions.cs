namespace RipDisc.Core;

public class RipOptions
{
    public string Title { get; set; } = string.Empty;

    /// <summary>A film's year, for a "Title (Year)" folder. Empty means none given; not used for a series.</summary>
    public string Year { get; set; } = string.Empty;

    /// <summary>The exact name of the title's folder, with any year and id. Empty: worked out from the title and year.</summary>
    public string Folder { get; set; } = string.Empty;

    /// <summary>What a series' files are named after: its folder, without an id.</summary>
    public string SeriesName => MovieFolder.WithoutId(Folder.Length > 0 ? Folder : Title);

    public bool Series { get; set; }
    public int Season { get; set; }

    /// <summary>
    /// Season 0 means "no season folder" unless this is set: then the disc goes to the
    /// series' "Season 0" folder, where Jellyfin looks for extras and specials.
    /// </summary>
    public bool SpecialsSeason { get; set; }

    /// <summary>A series rip that goes into a "Season N" folder (Season 0 only with <see cref="SpecialsSeason"/>).</summary>
    public bool HasSeasonFolder => Series && (Season > 0 || (SpecialsSeason && Season == 0));
    public int Disc { get; set; } = 1;

    /// <summary>Empty means use the config's defaultInputDrive.</summary>
    public string Drive { get; set; } = string.Empty;

    public int DriveIndex { get; set; } = -1;

    /// <summary>A drive ("F:") or a folder ("F:\Films"), see <see cref="OutputLocation"/>. Empty means use the config's defaultOutputDrive.</summary>
    public string OutputDrive { get; set; } = string.Empty;

    /// <summary>
    /// The folder the disc's big MKV files go in until they are encoded; the title's own folder
    /// is made inside it. Empty means use the config's tempRoot, where the logs and queue stay.
    /// </summary>
    public string WorkRoot { get; set; } = string.Empty;

    public bool Queue { get; set; }
    public bool Bluray { get; set; }

    /// <summary>An <see cref="EncodeQuality"/> key. Empty means Standard.</summary>
    public string Quality { get; set; } = string.Empty;

    /// <summary>"jellyfin" or "plex" for this rip only. Empty means use the config's libraryStyle.</summary>
    public string LibraryStyle { get; set; } = string.Empty;

    /// <summary>
    /// Open the folder in Explorer when the run ends. The Windows app turns this off and
    /// opens <see cref="RipPipeline.FolderToOpen"/> itself, so its tick box can be changed mid-rip.
    /// </summary>
    public bool OpenFolderWhenDone { get; set; } = true;
}

/// <summary>
/// Where rips are saved: a drive ("F:"), which gets the DVDs, Bluray and Series folders, or a
/// folder the user picked ("F:\Films"), which the title's folder goes straight into.
/// </summary>
public static class OutputLocation
{
    public static bool IsFolder(string? location) =>
        location != null && System.Text.RegularExpressions.Regex.IsMatch(location.Trim(), @"^[A-Za-z]:[\\/]+[^\\/\s]");

    public static string Normalize(string location) =>
        IsFolder(location) ? Path.GetFullPath(location.Trim()).TrimEnd('\\') : DriveLetter.Normalize(location);

    /// <summary>The drive a location is on: "F:" for "F:\Films".</summary>
    public static string DriveOf(string location) =>
        IsFolder(location) ? location.Trim()[..2] : DriveLetter.Normalize(location);

    /// <summary>The folder a film's or series' own folder goes in.</summary>
    public static string LibraryFolder(string location, bool series, bool bluray) =>
        IsFolder(location) ? Normalize(location)
        : $@"{DriveLetter.Normalize(location)}\{(series ? "Series" : MovieFolder.Library(bluray))}";
}

public static class DriveLetter
{
    // Same rule as Get-NormalizedDriveLetter in rip-disc.ps1: "F", "F:", "F:\", "F::" and
    // " F " all become "F:" rather than "F:\:" / "F:::".
    public static string Normalize(string drive)
    {
        var trimmed = drive.Trim().TrimEnd('\\').TrimEnd(':');
        if (trimmed.Length == 0)
            throw new ArgumentException("Drive letter is empty");
        return trimmed + ":";
    }
}
