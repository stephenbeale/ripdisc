namespace RipDisc.Core;

/// <summary>
/// Shows before a rip where its files will go and what they will be called, following the
/// same rules as <see cref="RipPaths"/> and Step 3 of <see cref="RipPipeline"/>. MakeMKV's
/// own title names are not known until the disc is ripped, so "title_t01" stands for them.
/// </summary>
public static class OutputPreview
{
    private const string Branch = "\u251C\u2500 ";
    private const string Last = "\u2514\u2500 ";
    private const string Down = "\u2502  ";
    private const string Space = "   ";

    /// <summary>The tree as lines, or one line saying what is missing.</summary>
    public static IReadOnlyList<string> Build(RipOptions options, RipConfig config, Func<string, bool>? folderExists = null)
    {
        folderExists ??= Directory.Exists;
        var title = options.Title.Trim();
        if (title.Length == 0)
            return new[] { "Type a title to see where the files will go." };
        if (!FolderName.IsSafe(title))
            return new[] { $"\"{title}\" has characters a folder cannot hold; Start rip offers a cleaned title." };

        RipPaths paths;
        try { paths = RipPaths.Create(options, config); }
        catch (ArgumentException) { return new[] { "Pick an output drive to see where the files will go." }; }

        var folder = paths.FinalOutputDir;
        var name = Path.GetFileName(folder);
        var extras = LibraryNaming.ExtrasFolder(config.PlexStyle) + "\\";
        var lines = new List<string>();
        void Row(string text, string note) => lines.Add(note.Length == 0 ? text : $"{text,-52} {note}");

        Row(folder + "\\", folderExists(folder) ? "already there: files are added" : "new folder");
        if (options.Series)
        {
            Row(Branch + $"{title}-title_t00.mp4", "one file per title on the disc,");
            Row(Last + $"{title}-title_t01.mp4 ...", "until the episodes are named (offered after)");
        }
        else if (options.Disc == 1)
        {
            Row(Branch + $"{name}{LibraryNaming.FeatureSuffix(config.PlexStyle, options.Bluray)}.mp4", "the film: the biggest title");
            Row(Last + extras, "");
            Row(Space + Last + $"{name}-Extra01.mp4 ...", "every other title, numbered");
        }
        else
        {
            Row(Last + extras, $"disc {options.Disc}: everything goes here");
            Row(Space + Last + $"{name}-Extra01.mp4 ...", "numbering follows any extras already there");
        }

        lines.Add("");
        lines.Add(options.Queue
            ? $"While ripping: {paths.MakeMkvOutputDir}\\ (encoded later by Process queue)"
            : $"While ripping: {paths.MakeMkvOutputDir}\\ (removed after encoding)");
        return lines;
    }
}
