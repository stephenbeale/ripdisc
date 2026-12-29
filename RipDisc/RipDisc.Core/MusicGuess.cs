using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>The title and artist to suggest for a CD, tidied for use as folder names.</summary>
/// <param name="Disc">Which disc of a set it is; 0 when it is not in one, or its editions do not agree.</param>
public sealed record MusicGuess(string Title, string Artist, int Disc, int Discs)
{
    // At the end only: "(disc 2)", "[Disc 2: Live]", ", CD 2", "(2009 Remaster)", "(Deluxe Edition)"
    private static readonly Regex DiscMark = new(@"\s*(?:[\(\[]\s*(?:disc|disk|cd)\s*\d+\b[^\)\]]*[\)\]]|(?:\s-|,|:)\s*(?:disc|disk|cd)\s*\d+)\s*$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex EditionMark = new(@"\s*[\(\[][^\(\)\[\]]*\b(?:remaster(?:ed)?|edition|version|reissue|explicit|bonus tracks?|unabridged)\b[^\(\)\[\]]*[\)\]]\s*$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <summary>
    /// Null unless the CD's own ID is known. Albums that only have the same track lengths are left to
    /// the rip script: given a name it would not look for them, and the track names would be lost.
    /// </summary>
    public static MusicGuess? From(IReadOnlyList<MusicMatch> found)
    {
        var fits = found.Where(m => m.Exact).ToList();
        var best = fits.FirstOrDefault(m => CleanTitle(m.Title).Length > 0);
        if (best == null)
            return null;
        var title = CleanTitle(best.Title);
        var same = fits.Where(m => CleanTitle(m.Title).Equals(title, StringComparison.OrdinalIgnoreCase)).ToList();
        // An album also sold with a bonus disc is not a set: every edition has to say so
        var inSet = same.All(m => m.Disc > 0 && m.Discs > 1 && m.Disc == best.Disc);
        return new(title, CleanArtist(best.Artist), inSet ? best.Disc : 0, inSet && same.All(m => m.Discs == best.Discs) ? best.Discs : 0);
    }

    public static string CleanTitle(string title)
    {
        var clean = Tidy(title);
        while (true)
        {
            var next = EditionMark.Replace(DiscMark.Replace(clean, ""), "").Trim();
            if (next.Length == 0 || next == clean)
                return clean;
            clean = next;
        }
    }

    public static string CleanArtist(string artist) =>
        Tidy(artist) is var a && Regex.IsMatch(a, @"^\[.*\]$") ? "" : a; // "[unknown]"

    // MusicBrainz writes typographic hyphens and quotes, which are hard to type and to search for
    private static string Tidy(string text) => Regex.Replace(
        Regex.Replace(Regex.Replace(text, "[\u2010-\u2015\u2212]", "-"), "[\u2018\u2019\u02BC]", "'").Replace('\u201C', '"').Replace('\u201D', '"'), @"\s+", " ").Trim();
}
