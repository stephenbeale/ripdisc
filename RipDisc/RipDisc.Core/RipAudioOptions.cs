namespace RipDisc.Core;

/// <summary>Everything rip-audio.ps1 can be told, as the Music tab offers it. Defaults match the script's.</summary>
public sealed record RipAudioOptions
{
    public string Drive { get; init; } = "";
    public string? OutputDrive { get; init; }
    public string Album { get; init; } = "";
    /// <summary>What is known of the CD in the drive (see DiscInfoFile).</summary>
    public string DiscInfo { get; init; } = "";
    public string Artist { get; init; } = "";
    /// <summary>flac, mp3, opus, aac, alac, wav, or a comma list such as "flac,mp3".</summary>
    public string Format { get; init; } = "flac";
    /// <summary>kbps for lossy formats (32-320); 0 = the encoder's default.</summary>
    public int Quality { get; init; }
    /// <summary>Format and bitrate as one text for the settings: "mp3@192", or "mp3" without a bitrate.</summary>
    public static string FormatKey(string format, int quality) => quality > 0 ? $"{format}@{quality}" : format;

    /// <summary>The format and bitrate (0 = none) of a <see cref="FormatKey"/>.</summary>
    public static (string Format, int Quality) ReadFormatKey(string key)
    {
        var parts = key.Split('@', 2);
        return (parts[0].Trim(), parts.Length > 1 && int.TryParse(parts[1], out var quality) ? quality : 0);
    }

    /// <summary>Save here instead of the drive's Music or Audiobooks folder: "F:\Talk".</summary>
    public string? OutputFolder { get; init; }
    /// <summary>An audiobook or course: Audiobooks\Author\Title\Disc N (see <see cref="AudiobookSet"/>).</summary>
    public bool Audiobook { get; init; }
    /// <summary>How many discs the audiobook has; 0 = not known.</summary>
    public int TotalDiscs { get; init; }
    /// <summary>Disc N of a set, saved in a "Disc N" folder inside the album's; 0 = not one of a set.</summary>
    public int DiscNum { get; init; }
    /// <summary>cyanrip paranoia 0-3; -1 = cyanrip's default (3).</summary>
    public int ParanoiaLevel { get; init; } = -1;
    /// <summary>Read retries 1-100; 0 = cyanrip's default (10).</summary>
    public int Retries { get; init; }
    public bool RequireMusicBrainz { get; init; }
    public bool CheckEbayPrice { get; init; }
    public bool CoverArt { get; init; } = true;
    /// <summary>Only add the album to ripaudio's queue, to rip later.</summary>
    public bool Queue { get; init; }

    public static readonly string[] LossyFormats = { "mp3", "opus", "aac" };
    public bool HasLossy => Format.Split(',').Any(f => LossyFormats.Contains(f.Trim()));
}
