namespace RipDisc.Core;

/// <summary>
/// Shows before a rip where its files will go and what they will be called, following the
/// same rules as <see cref="RipPaths"/> and Step 3 of <see cref="RipPipeline"/>. MakeMKV's
/// own title names are not known until the disc is ripped, so "title_t00" stands for them.
/// </summary>
/// <param name="Message">What is missing; everything else is then empty.</param>
/// <param name="Files">What each kind of file is, and its name inside the folder.</param>
/// <param name="Working">Where the files are while the disc is ripped.</param>
public sealed record OutputPreview(string Message, string Folder, bool FolderExists, IReadOnlyList<(string What, string Name)> Files, string Working)
{
    /// <summary>Something to know about the folder, shown in place of "New folder".</summary>
    public string Note { get; init; } = "";

    private static OutputPreview Missing(string message) => new(message, "", false, Array.Empty<(string, string)>(), "");

    public static OutputPreview Build(RipOptions options, RipConfig config, Func<string, bool>? folderExists = null)
    {
        var title = options.Title.Trim();
        if (title.Length == 0)
            return Missing("Type a title to see where the files will go.");
        if (!FolderName.IsSafe(title))
            return Missing($"\"{title}\" has characters a folder cannot hold; Start rip offers a cleaned title.");

        RipPaths paths;
        try { paths = RipPaths.Create(options, config); }
        catch (ArgumentException) { return Missing("Pick an output drive to see where the files will go."); }

        var folder = paths.FinalOutputDir;
        var name = Path.GetFileName(folder);
        var extras = ("Extras", $@"{paths.ExtrasFolderName}\{name}-Extra01.mp4, 02, 03...");
        var files = new List<(string, string)>();
        if (options.Series)
            files.Add(("Episodes", $"{options.SeriesName}-title_t00.mp4, t01, t02... until you name them"));
        else if (options.Disc == 1)
            files.AddRange(new[] { ("Film", $"{name}{LibraryNaming.FeatureSuffix(LibraryNaming.IsPlex(options, config), options.Bluray)}.mp4"), extras });
        else
            files.Add(extras);

        return new OutputPreview("", folder, (folderExists ?? Directory.Exists)(folder), files,
            $"While ripping, files are in {paths.MakeMkvOutputDir} ({(options.Queue ? "encoded later by Process queue" : "removed after encoding")})");
    }
}
