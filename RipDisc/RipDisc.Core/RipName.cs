using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>What a tab is ripping: the title, and the short part that tells discs apart ("S2 D1").</summary>
public sealed record RipName(string Title, string Detail)
{
    private static readonly Regex Status = new(
        @"^(?<title>.+?)(?: S(?<season>\d+))?(?: Disc (?<disc>\d+)|(?<extras>-extras))?(?: - (?:DONE|QUEUED|ERROR))?$", RegexOptions.Compiled);

    /// <param name="season">Null for a series kept without season folders.</param>
    public static RipName Of(string title, bool series, int? season, int disc) => new(title,
        series ? (season is { } s ? $"S{s} D{disc}" : $"D{disc}") : disc > 1 ? "extras" : "");

    /// <summary>The end of a tab's name: "S2 D1 (D:)". Either part may be empty.</summary>
    public static string TabEnd(string detail, string? drive) =>
        $"{detail} {(string.IsNullOrEmpty(drive) ? "" : $"({drive})")}".Trim();

    /// <summary>
    /// From the pipeline's status ("Queue: Show S2 Disc 1 - DONE"), which has the disc really
    /// being ripped, also when it was changed by a question. Null for a status about no title.
    /// </summary>
    public static RipName? FromStatus(string status)
    {
        if (status.StartsWith("RipDisc - ", StringComparison.Ordinal) || status.EndsWith(" - INPUT", StringComparison.Ordinal))
            return null;
        var m = Status.Match(status);
        if (!m.Success)
            return null;
        var disc = m.Groups["disc"].Success ? $"D{m.Groups["disc"].Value}" : "";
        var detail = m.Groups["extras"].Success ? "extras" : m.Groups["season"].Success && disc.Length > 0 ? $"S{m.Groups["season"].Value} {disc}" : disc;
        return new RipName(m.Groups["title"].Value + (m.Groups["season"].Success && disc.Length == 0 ? $" S{m.Groups["season"].Value}" : ""), detail);
    }
}
