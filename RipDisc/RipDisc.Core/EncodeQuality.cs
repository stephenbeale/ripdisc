namespace RipDisc.Core;

/// <summary>
/// How HandBrake encodes, best picture against time. The names are HandBrake's own presets.
/// "Fast" makes all sound stereo; the HQ ones keep surround sound beside a stereo track.
/// </summary>
/// <param name="Key">What is stored in the settings and the queue.</param>
/// <param name="TimeFactor">A rough guess of the time beside Standard, until past logs say better.</param>
public sealed record EncodeQuality(string Key, string Label, string Preset, double TimeFactor)
{
    public static readonly EncodeQuality Standard = new("standard", "Standard (stereo sound, quickest)", "Fast 1080p30", 1);
    public static readonly EncodeQuality High = new("high", "High (more detail, surround sound, slower)", "HQ 1080p30 Surround", 2);
    public static readonly EncodeQuality Highest = new("highest", "Highest (most detail, surround, slowest)", "Super HQ 1080p30 Surround", 4);
    public static readonly IReadOnlyList<EncodeQuality> All = new[] { Standard, High, Highest };

    /// <summary>"High"</summary>
    public string ShortName => Label.Split(" (")[0];

    /// <summary>Anything unknown or empty is Standard, what every rip used before there was a choice.</summary>
    public static EncodeQuality Of(string? key) =>
        All.FirstOrDefault(q => q.Key.Equals(key, StringComparison.OrdinalIgnoreCase)) ?? Standard;

    public override string ToString() => Label;
}
