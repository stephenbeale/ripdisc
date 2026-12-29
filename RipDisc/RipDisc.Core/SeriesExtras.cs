using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <param name="Label">What it is, as the user typed it; may be empty.</param>
public sealed record ExtraRename(string Name, string Label, string NewName);

/// <summary>
/// Names the extras of a series that were ripped into its Season 0 folder. Nothing on the disc or
/// online says what they are, so the user does; the names are those rename-series.ps1 gives
/// extras: "Title-S02-D3-Extra01-Making of.mp4".
/// </summary>
public static class SeriesExtras
{
    private static readonly Regex Named = new(@"-S\d{2,}-(?:E\d|(?:D\d+-)?Extra\d)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly string[] Video = { ".mp4", ".mkv", ".m4v" };
    private const string Manifest = "rename-manifest.csv", Undo = "undo-rename.ps1";

    public static bool IsExtrasFolder(string path) =>
        path.Split('\\', StringSplitOptions.RemoveEmptyEntries) is { Length: >= 3 } parts && parts[^1].Equals("Season 0", StringComparison.OrdinalIgnoreCase);

    /// <summary>The series' name as its files have it.</summary>
    public static string TitleOf(string folder) => MovieFolder.WithoutId(Path.GetFileName(Path.GetDirectoryName(folder.TrimEnd('\\'))) ?? "");

    /// <summary>The videos there that still have the disc's own names.</summary>
    public static IReadOnlyList<string> Unnamed(string folder) =>
        Directory.EnumerateFiles(folder).Where(f => Video.Contains(Path.GetExtension(f).ToLowerInvariant())).Select(f => Path.GetFileName(f)!)
            .Where(n => !Named.IsMatch(n)).Order(StringComparer.OrdinalIgnoreCase).ToList();

    /// <summary>The season they probably belong to, the newest one there is, and the disc after its last (an extras disc usually is the last).</summary>
    public static (int Season, int Disc) Guess(string folder)
    {
        static int Highest(string? parent, string pattern) => parent == null || !Directory.Exists(parent) ? 0
            : Directory.GetDirectories(parent).Select(d => Regex.Match(Path.GetFileName(d), pattern, RegexOptions.IgnoreCase))
                .Where(m => m.Success).Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).DefaultIfEmpty(0).Max();
        var series = Path.GetDirectoryName(folder.TrimEnd('\\'));
        var season = Highest(series, @"^Season (\d{1,2})$");
        return (season, season == 0 ? 1 : Highest(Path.Combine(series!, $"Season {season}"), @"^Disc ?(\d{1,2})$") + 1);
    }

    /// <summary>The new names, in the order given, numbered on from the extras of that disc already there.</summary>
    public static IReadOnlyList<ExtraRename> Plan(string folder, int season, int disc, IEnumerable<(string Name, string Label)> files)
    {
        var start = $"{TitleOf(folder)}-S{season:00}-{(disc > 0 ? $"D{disc}-" : "")}Extra";
        var number = Directory.EnumerateFiles(folder).Select(f => Path.GetFileName(f)!).Where(n => n.StartsWith(start, StringComparison.OrdinalIgnoreCase))
            .Select(n => Regex.Match(n[start.Length..], @"^\d+")).Where(m => m.Success).Select(m => int.Parse(m.Value, CultureInfo.InvariantCulture)).DefaultIfEmpty(0).Max();
        return files.Select(f =>
        {
            var label = Label(f.Label);
            return new ExtraRename(f.Name, label, $"{start}{++number:00}{(label.Length > 0 ? "-" + label : "")}{Path.GetExtension(f.Name)}");
        }).ToList();
    }

    // As Get-SeriesExtraLabel in SeriesEpisodes.ps1
    internal static string Label(string text)
    {
        var label = Regex.Replace(Regex.Replace(text, @"[\\/:*?""<>|\x00-\x1F\x7F]", " "), @"\s+", " ").Trim(' ', '.', '-');
        if (label.Length <= 50)
            return label;
        var cut = label[..50];
        return (cut.LastIndexOf(' ') is >= 25 and var space ? cut[..space] : cut).Trim(' ', '.', '-');
    }

    /// <summary>
    /// Writes the undo list and undo-rename.ps1 first, then renames. Never overwrites. Returns the
    /// files that kept their names, with the reason.
    /// </summary>
    public static IReadOnlyList<string> Apply(string folder, IReadOnlyList<ExtraRename> plan)
    {
        const string header = "\"OriginalName\",\"NewName\",\"Kind\",\"OriginalPath\",\"NewPath\",\"Timestamp\"";
        var manifest = Path.Combine(folder, Manifest);
        var append = File.Exists(manifest);
        if (append && File.ReadLines(manifest).FirstOrDefault() != header)
            throw new InvalidOperationException($"{manifest} is not a list RipDisc wrote, so nothing was renamed.");
        static string Csv(params string[] fields) => string.Join(',', fields.Select(f => $"\"{f.Replace("\"", "\"\"")}\""));
        var now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        var rows = plan.Select(p => Csv(p.Name, p.NewName, "Extra", Path.Combine(folder, p.Name), Path.Combine(folder, p.NewName), now)).ToList();
        PackedScripts.Write("scripts/" + Undo, folder, Undo);
        if (append)
            File.AppendAllLines(manifest, rows, new UTF8Encoding(false));
        else
            File.WriteAllLines(manifest, rows.Prepend(header), new UTF8Encoding(true)); // Windows PowerShell needs the mark to read accents

        var kept = new List<string>();
        foreach (var p in plan)
        {
            try { File.Move(Path.Combine(folder, p.Name), Path.Combine(folder, p.NewName)); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { kept.Add($"{p.Name}: {ex.Message}"); }
        }
        return kept;
    }
}
