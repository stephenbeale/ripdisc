using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>
/// Numbered extras names ("Film (2004)-Extra01.mp4") instead of MakeMKV's "title_t01".
/// Numbering carries on after the highest "&lt;Film&gt;-Extra##" already in the folder, so a Disc 2
/// never reuses Disc 1's numbers and nothing is overwritten. Same rule as Load-Config.ps1
/// (Get-NextExtraFileName).
/// </summary>
public static class ExtraNames
{
    public static string Next(string extrasDir, string filmName, string extension, IEnumerable<string>? alsoTaken = null)
    {
        var taken = new HashSet<string>(alsoTaken ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
        var existing = Directory.Exists(extrasDir)
            ? Directory.GetFiles(extrasDir).Select(Path.GetFileName).OfType<string>()
            : Enumerable.Empty<string>();
        var pattern = new Regex("^" + Regex.Escape(filmName) + @"-Extra(\d+)(?:\.|$)", RegexOptions.IgnoreCase);
        var highest = existing.Concat(taken)
            .Select(n => pattern.Match(n))
            .Where(m => m.Success)
            .Select(m => int.Parse(m.Groups[1].Value))
            .DefaultIfEmpty(0)
            .Max();
        for (var n = highest + 1; ; n++)
        {
            var name = $"{filmName}-Extra{n:D2}{extension}";
            if (!File.Exists(Path.Combine(extrasDir, name)) && !taken.Contains(name))
                return name;
        }
    }
}
