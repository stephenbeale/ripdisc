using System.Text.Json;

namespace RipDisc.Core;

/// <summary>
/// Choices the Windows app remembers between runs. Kept per user, apart from
/// ripdisc-config.json, so the app never rewrites the config the scripts share.
/// </summary>
public class AppSettings
{
    public static string DefaultPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "RipTools", "ripdiscgui-settings.json");

    /// <summary>Open the finished files straight away. Off: ask Yes / No when a rip ends.</summary>
    public bool OpenWithoutAsking { get; set; }

    /// <summary>Offer to name the episodes when a series disc is done.</summary>
    public bool OfferEpisodeNames { get; set; } = true;

    /// <summary>Put the episodes' own names in their file names.</summary>
    public bool AddEpisodeNames { get; set; } = true;

    /// <summary>Put a title's year in its folder's name.</summary>
    public bool AddYear { get; set; } = true;

    /// <summary>Put the IMDb id of a title that was looked up in its folder's name.</summary>
    public bool AddImdbId { get; set; } = true;

    /// <summary>"D:", or null to use ripdisc-config.json's defaultInputDrive.</summary>
    public string? DiscDrive { get; set; }

    /// <summary>"F:" or a folder like "F:\Films", or null to use ripdisc-config.json's defaultOutputDrive.</summary>
    public string? OutputDrive { get; set; }

    /// <summary>Where the big MKV files go while a disc is ripped, or null to use ripdisc-config.json's tempRoot.</summary>
    public string? WorkRoot { get; set; }

    /// <summary>Where a Music tab last saved music, and audiobooks: a drive or a folder.</summary>
    public string? MusicOutput { get; set; }
    public string? AudiobookOutput { get; set; }

    /// <summary>The format new Music tabs start with, and audiobooks: "mp3" or "mp3@192" (see
    /// <see cref="RipAudioOptions.FormatKey"/>). Null: the app's own choice.</summary>
    public string? MusicFormat { get; set; }
    public string? AudiobookFormat { get; set; }

    public bool QueueEncode { get; set; }

    /// <summary>An <see cref="EncodeQuality"/> key, or null for Standard.</summary>
    public string? Quality { get; set; }

    /// <summary>The dark look, switched with Dark / Light at the top of the window.</summary>
    public bool DarkMode { get; set; }

    /// <summary>Boxes of the form the user has closed, by heading.</summary>
    public List<string>? ClosedCards { get; set; }

    /// <summary>Output drives the user said no to making the default, so they are not asked again.</summary>
    public List<string> DeclinedOutputDrives { get; set; } = new();

    /// <summary>The user's names for drives, by the drive's own ID (see <see cref="Core.DriveNames"/>).</summary>
    public Dictionary<string, string>? DriveNames { get; set; }

    /// <summary>Offer to make a drive the default: it is not already, and was not turned down before.</summary>
    public bool ShouldOfferOutputDrive(string drive, string? currentDefault) =>
        !string.Equals(drive, currentDefault, StringComparison.OrdinalIgnoreCase) &&
        !(DeclinedOutputDrives ?? new()).Contains(drive, StringComparer.OrdinalIgnoreCase);

    /// <summary>A missing or unreadable file means the defaults.</summary>
    public static AppSettings Load(string path)
    {
        try
        {
            return JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(path)) ?? new AppSettings();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return new AppSettings();
        }
    }

    /// <summary>Changes some settings and keeps the rest as they are on disk.</summary>
    public static bool Update(string path, Action<AppSettings> change)
    {
        var settings = Load(path);
        settings.DeclinedOutputDrives ??= new();
        change(settings);
        return settings.Save(path);
    }

    /// <summary>Returns false when the file could not be written; the choice then lasts for this run only.</summary>
    public bool Save(string path)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, JsonSerializer.Serialize(this));
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }
}
