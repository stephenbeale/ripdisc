using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>A disc volume label turned into a likely title, plus any season/disc numbers in it.</summary>
public record DiscLabelInfo(string Title, int SeasonHint, int DiscHint);

/// <summary>
/// C# port of Clean-DiscName in rip-disc.ps1: "MICHAEL_COLLINS_B_16X9LB_PAL_1" becomes
/// "Michael Collins", "THE_OFFICE_S2D3" becomes "The Office" with season 2, disc 3.
/// </summary>
public static class DiscLabel
{
    // Labels that say nothing about the film: authoring-tool defaults and Windows' own names
    private static readonly Regex Generic = new(
        @"^(?i)(audio cd|dvd[_ ]?video|dvdvolume|dvd|bdrom|bd[_ ]?rom|blu-?ray|logical_volume_id|volume_?\d*|disc|cd|new volume|untitled|no label)$",
        RegexOptions.Compiled);

    private static readonly Regex FormatCode = new(
        @"^(?i)(PAL|NTSC|SECAM|(16X9|4X3|169|43)(LB|WS|FS|ANA)?|LB|ANA|ANAMORPHIC|WIDESCREEN|FULLSCREEN|R[0-8]|REGION[0-8]?|DVD[59]?|DL)$",
        RegexOptions.Compiled);

    /// <summary>True when the label is empty or a generic name like "DVD_VIDEO" or "Audio CD".</summary>
    public static bool IsGeneric(string? label) =>
        string.IsNullOrWhiteSpace(label) || Generic.IsMatch(label.Trim());

    /// <summary>Returns null for an empty or generic label.</summary>
    public static DiscLabelInfo? Clean(string? rawLabel)
    {
        if (IsGeneric(rawLabel))
            return null;

        var cleaned = rawLabel!.Trim();

        int seasonHint = 0;
        var m = Regex.Match(cleaned, @"(?i)S(\d{1,2})(?:E\d|D\d|\b)");
        if (!m.Success)
            m = Regex.Match(cleaned, @"(?i)Season[\s._]?(\d{1,2})");
        if (m.Success)
            seasonHint = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);

        int discHint = 0;
        m = Regex.Match(cleaned, @"(?i)D(\d{1,2})(?:\b|_)");
        if (!m.Success)
            m = Regex.Match(cleaned, @"(?i)Disc[\s._]?(\d{1,2})");
        if (m.Success)
            discHint = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);

        foreach (var pattern in new[]
        {
            @"(?i)_D\d+", @"(?i)_WS$", @"(?i)_FS$", @"(?i)_SE$", @"(?i)_CE$", @"(?i)_DISC\d+",
            @"(?i)S\d{1,2}D\d{1,2}", @"(?i)Season[\s._]?\d+", @"(?i)Disc[\s._]?\d+"
        })
            cleaned = Regex.Replace(cleaned, pattern, "");

        cleaned = cleaned.Replace('_', ' ');
        // Characters a folder name cannot hold ("<HISTORY_OF_DAVID_COPPERFIELD>")
        cleaned = Regex.Replace(cleaned, @"[<>:""/\\|?*]", " ");

        // Separate season/disc tokens ("SILICON VALLEY S1 D2"); rip-disc.ps1 only strips S1D2
        cleaned = Regex.Replace(cleaned, @"(?i)\b[SD]\d{1,2}\b", "");
        cleaned = Regex.Replace(cleaned, @"\s+", " ").Trim();

        // Mastering codes: drop everything from the first format/region code after the first
        // word, plus a lone letter or number before it while at least two words are left
        var words = cleaned.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToList();
        var cut = -1;
        for (int i = 1; i < words.Count; i++)
        {
            if (FormatCode.IsMatch(words[i])) { cut = i; break; }
        }
        if (cut > 0)
        {
            words = words.Take(cut).ToList();
            while (words.Count > 2 && Regex.IsMatch(words[^1], @"^([A-Za-z]|\d{1,2})$"))
                words.RemoveAt(words.Count - 1);
            cleaned = string.Join(' ', words);
        }

        cleaned = CultureInfo.CurrentCulture.TextInfo.ToTitleCase(cleaned.ToLowerInvariant());
        return cleaned.Length == 0 ? null : new DiscLabelInfo(cleaned, seasonHint, discHint);
    }
}
