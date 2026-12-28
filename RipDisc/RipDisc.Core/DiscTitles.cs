using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>One title MakeMKV can copy. <paramref name="Id"/> is the number its "mkv" command takes.</summary>
/// <param name="Tracks">Its video, audio and subtitle tracks, to compare with another title's.</param>
public sealed record DiscTitle(int Id, long Bytes, TimeSpan Length, string File = "", string Tracks = "")
{
    public string Name => File.Length > 0 ? File : $"title {Id}";
}

public sealed record SkippedTitle(DiscTitle Title, string Reason);

/// <summary>
/// Finds titles a disc lists more than once before they are copied, from MakeMKV's own list:
/// the exact size, length and tracks. <see cref="RepeatedTitles"/> compares the files afterwards.
/// </summary>
public static class DiscTitles
{
    // DVD video is about this many bytes a second; only used to judge whether a list is worth getting
    private const long TypicalBytesPerSecond = 700_000;

    private static readonly Regex Added = new(@"^Title #\d+ was added \(.*?(\d+):(\d\d):(\d\d)\)", RegexOptions.Compiled);
    private static readonly Regex TitleInfo = new(@"^TINFO:(\d+),(\d+),\d+,""(.*)""\s*$", RegexOptions.Compiled);
    // Type, language, codec and channels of a track
    private static readonly Regex TrackInfo = new(@"^SINFO:(\d+),(\d+),(1|3|5|14),\d+,""(.*)""\s*$", RegexOptions.Compiled);
    private static readonly Regex RobotProgress = new(@"^PRGV:(\d+),(\d+),(\d+)", RegexOptions.Compiled);
    private static readonly Regex Time = new(@"^(\d+):(\d\d):(\d\d)$", RegexOptions.Compiled);

    /// <summary>The length in "Title #1 was added (52 cell(s), 3:21:09)", printed before copying starts; null for any other line.</summary>
    public static TimeSpan? AddedLength(string line) => Added.Match(line) is { Success: true } m ? Span(m) : null;

    /// <summary>MakeMKV's title list ("makemkvcon -r info").</summary>
    public static IReadOnlyList<DiscTitle> Parse(string output)
    {
        var titles = new SortedDictionary<int, DiscTitle>();
        var tracks = new Dictionary<int, List<string>>();
        foreach (var raw in output.Split('\n'))
        {
            var line = raw.TrimEnd('\r');
            if (TrackInfo.Match(line) is { Success: true } s && int.TryParse(s.Groups[1].Value, out var of))
                (tracks.TryGetValue(of, out var list) ? list : tracks[of] = new()).Add($"{s.Groups[2].Value}.{s.Groups[3].Value}={s.Groups[4].Value}");
            if (TitleInfo.Match(line) is not { Success: true } m || !int.TryParse(m.Groups[1].Value, out var id))
                continue;
            var title = titles.TryGetValue(id, out var known) ? known : new DiscTitle(id, 0, TimeSpan.Zero);
            var value = m.Groups[3].Value;
            titles[id] = m.Groups[2].Value switch
            {
                "9" when Time.Match(value) is { Success: true } t => title with { Length = Span(t) },
                "11" when long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var bytes) => title with { Bytes = bytes },
                "27" => title with { File = value },
                _ => title
            };
        }
        return titles.Values.Select(t => t with { Tracks = tracks.TryGetValue(t.Id, out var list) ? string.Join("|", list) : "" }).ToList();
    }

    /// <summary>Titles that need not be copied: later copies of one, and for a series the "play all" title.</summary>
    public static IReadOnlyList<SkippedTitle> Repeats(IReadOnlyList<DiscTitle> titles, bool series)
    {
        var skipped = new List<SkippedTitle>();
        var kept = new List<DiscTitle>();
        foreach (var title in titles.OrderBy(t => t.Id))
        {
            var original = kept.FirstOrDefault(k => k.Bytes > 0 && k.Bytes == title.Bytes && k.Tracks == title.Tracks &&
                                                    (k.Length - title.Length).Duration() <= TimeSpan.FromSeconds(1));
            if (original == null)
                kept.Add(title);
            else
                skipped.Add(new SkippedTitle(title, $"the same size, length and tracks as {original.Name}"));
        }
        if (series && kept.Count > 2)
        {
            var whole = kept.OrderByDescending(k => k.Bytes).First();
            if (PartsOf(whole, kept.Where(k => k != whole).ToList()) is > 1 and var parts)
                skipped.Add(new SkippedTitle(whole, $"{parts} of the other titles joined together (\"play all\")"));
        }
        return skipped;
    }

    // Titles next to each other on the disc whose sizes and lengths both add up to the whole
    private static int PartsOf(DiscTitle whole, List<DiscTitle> others)
    {
        for (var first = 0; first < others.Count; first++)
        {
            long bytes = 0;
            var length = TimeSpan.Zero;
            for (var last = first; last < others.Count && bytes <= whole.Bytes; last++)
            {
                bytes += others[last].Bytes;
                length += others[last].Length;
                var count = last - first + 1;
                if (count > 1 && Math.Abs(bytes - whole.Bytes) <= whole.Bytes / 1000 &&
                    (length - whole.Length).Duration() <= TimeSpan.FromSeconds(count + 1)) // lengths are in whole seconds
                    return count;
            }
        }
        return 0;
    }

    /// <summary>
    /// Whether getting the title list and copying title by title should be quicker than copying
    /// everything, going by the lengths alone. The disc is opened again for each.
    /// </summary>
    public static bool WorthListing(IReadOnlyList<TimeSpan> lengths, bool series, TimeSpan openTime)
    {
        var titles = lengths.Select((l, i) => new DiscTitle(i, (long)l.TotalSeconds * TypicalBytesPerSecond, l)).ToList();
        var skipped = Repeats(titles, series);
        return SavesTime(skipped, titles.Count - skipped.Count + 1, openTime);
    }

    /// <summary>Whether not copying these saves more than opening the disc that many more times costs.</summary>
    public static bool SavesTime(IReadOnlyList<SkippedTitle> skipped, int extraOpens, TimeSpan openTime)
    {
        // A drive that takes long to open a disc is slow at copying it too
        var bytesPerSecond = openTime > TimeSpan.FromMinutes(2) ? 4_000_000 : 7_000_000;
        return skipped.Count > 0 && skipped.Sum(s => s.Title.Bytes) / (double)bytesPerSecond > extraOpens * openTime.TotalSeconds;
    }

    /// <summary>Robot mode's progress line in the form the normal mode prints; null for any other line.</summary>
    public static string? AsPlainProgress(string line)
    {
        if (RobotProgress.Match(line) is not { Success: true } m)
            return null;
        var (current, total, max) = (double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture), double.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture));
        return max <= 0 ? null : PlainProgress((int)(current / max * 100), (int)(total / max * 100));
    }

    public static string PlainProgress(int current, int total) => $"Current progress - {current}%  , Total progress - {total}%";

    private static TimeSpan Span(Match m) => new(
        int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture), int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture));
}
