namespace RipDisc.Core;

/// <summary>
/// The programs a music CD needs: cyanrip reads it (needed); metaflac puts names and the cover in
/// FLAC files. winget changes PATH, but a program that is already running does not see that, so
/// winget's folders are looked in directly.
/// </summary>
public sealed record MusicTools(string? CyanRip, string? MetaFlac)
{
    public const string CyanRipPackage = "cyanreg.cyanrip";
    public const string FlacPackage = "Xiph.FLAC";

    public static MusicTools Find() => Find(Environment.GetEnvironmentVariable("PATH") ?? "",
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData));

    internal static MusicTools Find(string path, string localAppData) =>
        new(Find("cyanrip.exe", CyanRipPackage, path, localAppData), Find("metaflac.exe", FlacPackage, path, localAppData));

    /// <summary>The PATH for ripaudio, with the folders of the programs that were found in front.</summary>
    public string PathFor(string path) =>
        string.Join(';', new[] { CyanRip, MetaFlac }.OfType<string>().Select(f => Path.GetDirectoryName(f)!)
            .Distinct(StringComparer.OrdinalIgnoreCase).Append(path).Where(p => p.Length > 0));

    private static string? Find(string exe, string package, string path, string localAppData)
    {
        var winget = Path.Combine(localAppData, "Microsoft", "WinGet");
        foreach (var folder in path.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Append(Path.Combine(winget, "Links")))
        {
            var file = Path.Combine(folder.Trim('"'), exe);
            if (File.Exists(file))
                return file;
        }
        try
        {
            var packages = Path.Combine(winget, "Packages");
            // FLAC comes as Win32 and Win64
            return !Directory.Exists(packages) ? null : Directory.EnumerateDirectories(packages, package + "_*")
                .SelectMany(d => Directory.EnumerateFiles(d, exe, SearchOption.AllDirectories))
                .OrderBy(f => f.Contains("Win32", StringComparison.OrdinalIgnoreCase)).FirstOrDefault();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return null; }
    }
}
