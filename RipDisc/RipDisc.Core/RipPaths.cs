namespace RipDisc.Core;

/// <summary>Where a rip's files go, worked out once from the options and config.</summary>
public class RipPaths
{
    public required string DriveLetter { get; init; }
    /// <summary>The drive, or the folder the user picked.</summary>
    public required string OutputDriveLetter { get; init; }
    public required string MakeMkvOutputDir { get; init; }
    public required string FinalOutputDir { get; init; }
    public string ExtrasFolderName { get; init; } = "extras";
    public string ExtrasDir => Path.Combine(FinalOutputDir, ExtrasFolderName);

    /// <summary>
    /// Where MakeMKV saves the disc: one folder per disc and season, named as rip-disc.ps1 does,
    /// so discs of one series can be ripped side by side. Touches no drive.
    /// </summary>
    public static string WorkFolder(RipOptions options, RipConfig config)
    {
        var title = Path.Combine(string.IsNullOrWhiteSpace(options.WorkRoot) ? config.TempRoot : options.WorkRoot, options.Title);
        if (!options.Series)
            return options.Disc > 1 ? Path.Combine(title, $"Disc{options.Disc}") : title;
        return options.HasSeasonFolder
            ? Path.Combine(title, $"Season{options.Season}", $"Disc{options.Disc}")
            : Path.Combine(title, $"Disc{options.Disc}");
    }

    /// <summary>
    /// Why a rip cannot use the picked temporary folder, or null when it can. It must not share a
    /// folder with the finished files: what is in the temporary one may be deleted.
    /// </summary>
    public static string? WorkFolderProblem(string workFolder, string finalFolder, Func<string, bool>? rootExists = null)
    {
        static string Whole(string folder) => Path.GetFullPath(folder).TrimEnd('\\') + "\\";
        var root = Path.GetPathRoot(Path.GetFullPath(workFolder))!;
        if (!(rootExists ?? Directory.Exists)(root))
            return $"The drive for temporary files ({root.TrimEnd('\\')}) is not connected. Connect it, or pick another folder for temporary files.";
        var (work, final) = (Whole(workFolder), Whole(finalFolder));
        return work.StartsWith(final, StringComparison.OrdinalIgnoreCase) || final.StartsWith(work, StringComparison.OrdinalIgnoreCase)
            ? $"The temporary files and the finished files would share a folder:\n\n{workFolder}\n{finalFolder}\n\nPick another folder for temporary files."
            : null;
    }

    public static RipPaths Create(RipOptions options, RipConfig config)
    {
        var driveLetter = Core.DriveLetter.Normalize(
            string.IsNullOrWhiteSpace(options.Drive) ? config.DefaultInputDrive : options.Drive);
        var output = OutputLocation.Normalize(
            string.IsNullOrWhiteSpace(options.OutputDrive) ? config.DefaultOutputDrive : options.OutputDrive);

        string finalOutputDir;
        if (options.Series)
        {
            var seriesBaseDir = Path.Combine(OutputLocation.LibraryFolder(output, series: true, options.Bluray), options.Folder.Length > 0 ? options.Folder : options.Title);
            var seasonDir = options.HasSeasonFolder
                ? Path.Combine(seriesBaseDir, $"Season {options.Season}")
                : seriesBaseDir;
            // A folder per disc, as rip-disc.ps1 does: discs ripped side by side stay apart, and the
            // renamer carries on each disc's numbering from the one before. Specials share Season 0.
            finalOutputDir = options.SpecialsSeason && options.Season == 0
                ? seasonDir
                : Path.Combine(seasonDir, $"Disc{options.Disc}");
        }
        else
        {
            // Blu-rays go to their own library folder, as rip-disc.ps1 does
            var parentDir = OutputLocation.LibraryFolder(output, series: false, options.Bluray);
            var folder = options.Folder.Length > 0 ? options.Folder
                : MovieFolder.IsYear(options.Year)
                ? MovieFolder.FindExisting(parentDir, options.Title, options.Year) ?? MovieFolder.Name(options.Title, options.Year)
                : MovieFolder.FindExisting(parentDir, options.Title) ?? options.Title;
            finalOutputDir = Path.Combine(parentDir, folder);
        }

        return new RipPaths
        {
            DriveLetter = driveLetter,
            OutputDriveLetter = output,
            MakeMkvOutputDir = WorkFolder(options, config),
            FinalOutputDir = finalOutputDir,
            ExtrasFolderName = LibraryNaming.ExtrasFolder(LibraryNaming.IsPlex(options, config))
        };
    }
}
