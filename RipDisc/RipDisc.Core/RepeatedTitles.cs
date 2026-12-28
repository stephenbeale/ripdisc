using System.Globalization;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>An MKV whose video is all in other MKVs of the same rip.</summary>
public sealed record RepeatedTitle(string File, string Reason);

/// <summary>
/// Finds titles a disc lists more than once: the same episode under two numbers, and the "play
/// all" title that holds every episode. The data itself is compared, at several places in each
/// file, never just the sizes; whatever cannot be checked is not reported.
/// </summary>
public static class RepeatedTitles
{
    private const int BlockSize = 256;
    private const long SmallestFile = 1024 * 1024;
    // Copies of one title differ by a few bytes in their headers
    private const int CopyTolerance = 4096;
    private const int JoinTolerance = 1024 * 1024;
    private static readonly double[] CopySamples = { .05, .15, .25, .35, .45, .55, .65, .75, .85, .95 };
    private static readonly double[] JoinSamples = { .1, .3, .5, .7, .9 };
    private static readonly Regex TitleNumber = new(@"_?t(\d+)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <param name="series">Also look for a "play all" title. In a film such a title is the film.</param>
    public static IReadOnlyList<RepeatedTitle> Find(IEnumerable<string> files, bool series)
    {
        var repeated = new List<RepeatedTitle>();
        var titles = new List<(string Path, FileStream Data)>();
        try
        {
            // The first number a title was given is the one kept
            foreach (var file in files.OrderBy(Number).ThenBy(f => f, StringComparer.OrdinalIgnoreCase))
            {
                var data = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read);
                titles.Add((file, data));
            }

            var kept = new List<(string Path, FileStream Data)>();
            foreach (var title in titles)
            {
                var original = kept.FirstOrDefault(k => IsCopy(title.Data, k.Data));
                if (original.Path == null)
                    kept.Add(title);
                else
                    repeated.Add(new RepeatedTitle(title.Path, $"the same video as {Path.GetFileName(original.Path)}"));
            }

            if (series && kept.Count > 2)
            {
                var longest = kept.OrderByDescending(k => k.Data.Length).First();
                var parts = PartsOf(longest.Data, kept.Where(k => k.Path != longest.Path).ToList());
                if (parts > 1)
                    repeated.Add(new RepeatedTitle(longest.Path, $"{parts} of the other files joined together (\"play all\")"));
            }
            return repeated;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return Array.Empty<RepeatedTitle>(); // everything is encoded, as if nothing had been found
        }
        finally
        {
            foreach (var (_, data) in titles)
                data.Dispose();
        }
    }

    private static int Number(string file) =>
        TitleNumber.Match(Path.GetFileNameWithoutExtension(file)) is { Success: true } m &&
        int.TryParse(m.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : int.MaxValue;

    private static bool IsCopy(FileStream a, FileStream b) =>
        a.Length >= SmallestFile && Math.Abs(a.Length - b.Length) <= CopyTolerance &&
        CopySamples.All(at => Locate(a, (long)(a.Length * at), b, (long)(a.Length * at), CopyTolerance * 2) != null);

    /// <summary>How many of the others, end to end, make up the whole title; 0 when they do not.</summary>
    private static int PartsOf(FileStream whole, List<(string Path, FileStream Data)> others)
    {
        var left = others.Where(o => o.Data.Length >= SmallestFile).ToList();
        long position = 0;
        var parts = 0;
        while (left.Count > 0)
        {
            var found = -1;
            for (var i = 0; i < left.Count && found < 0; i++)
            {
                if (StartOf(left[i].Data, whole, position) is not { } start)
                    continue;
                position = start + left[i].Data.Length;
                found = i;
            }
            if (found < 0)
                break;
            left.RemoveAt(found);
            parts++;
        }
        // Nothing in it but those parts: 0.2% is a few seconds of an episode
        return Math.Abs(whole.Length - position) <= Math.Max(JoinTolerance, whole.Length / 500) ? parts : 0;
    }

    private static long? StartOf(FileStream part, FileStream whole, long expected)
    {
        long? start = null;
        foreach (var at in JoinSamples)
        {
            var offset = (long)(part.Length * at);
            if (Locate(part, offset, whole, expected + offset, JoinTolerance) is not { } found)
                return null;
            start = found - offset;
        }
        return start;
    }

    /// <summary>Where a block of one file is in another, near where it is expected; null when it is not there.</summary>
    private static long? Locate(FileStream from, long offset, FileStream inside, long expected, int tolerance)
    {
        var block = Read(from, offset, BlockSize);
        // Padding is alike in any two files, so it proves nothing
        if (block.Length < BlockSize || block.Distinct().Count() < 32)
            return null;
        var start = Math.Max(0, expected - tolerance);
        var length = expected + tolerance + BlockSize - start;
        if (length <= 0 || start >= inside.Length)
            return null;
        var index = Read(inside, start, (int)length).AsSpan().IndexOf(block);
        return index < 0 ? null : start + index;
    }

    private static byte[] Read(FileStream file, long offset, int count)
    {
        var buffer = new byte[Math.Max(0, Math.Min(count, file.Length - offset))];
        file.Position = offset;
        file.ReadExactly(buffer);
        return buffer;
    }
}
