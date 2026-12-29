using System.Diagnostics;
using System.Text.Json;

namespace RipDisc.Core;

/// <summary>One file in the rename script's plan.</summary>
public sealed record RenameItem(string Folder, string OriginalName, string NewName, string Kind, double? DurationSec, string Note, bool Skip);

/// <summary>A series at TVmaze: "The Office (2001)".</summary>
public sealed record NamedShow(int Id, string Text);

/// <summary>Where the episodes' own names came from. No show: Message says why, Choices are the series sharing the title.</summary>
public sealed record EpisodeNameSource(NamedShow? Show, IReadOnlyList<NamedShow>? Choices, string? Message);

/// <summary>What rename-series.ps1 would do, or did.</summary>
public sealed record RenameReport(int Folders, int Renamed, int Skipped, int Failed, IReadOnlyList<RenameItem> Items, EpisodeNameSource? Names = null,
    IReadOnlyList<LeftOutFolder>? LeftOut = null, IReadOnlyList<LockedFile>? Locked = null)
{
    /// <summary>Says which files kept their old name because they are in use, by what, and what to do; empty when none did.</summary>
    public string LockedText()
    {
        if (Locked is not { Count: > 0 } files)
            return "";
        var programs = FileUse.Programs(files.Select(f => f.Path));
        var one = files.Count == 1;
        return $"{(one ? "1 file is" : $"{files.Count} files are")} open in {(programs.Count > 0 ? string.Join(" and ", programs) : "another program (a video player?)")}, so {(one ? "it kept its" : "they kept their")} old name: "
            + $"{string.Join(", ", files.Select(f => f.Name))}. Close {(programs.Count > 0 ? string.Join(" and ", programs) : "that program")}, then rename again.";
    }

    /// <summary>Says which discs are left out because of a running rip, and what to do; empty when none are.</summary>
    public string LeftOutText
    {
        get
        {
            string Discs(string why) => string.Join(", ", (LeftOut ?? Array.Empty<LeftOutFolder>()).Where(f => f.Why == why).Select(f => Path.GetFileName(f.Folder)));
            var (ripping, after) = (Discs("Ripping"), Discs("After"));
            var said = ripping.Length > 0 ? $"Left out while a rip is still saving there: {ripping}." : "";
            if (after.Length > 0)
                said += $" Left out because the episode numbers depend on a disc still being ripped: {after}. To name one now, pick its own folder and set the first episode number.";
            return said.Trim();
        }
    }
}

/// <summary>A file that kept its old name because it is in use, and what it was going to be (Episode, Extra or Special).</summary>
public sealed record LockedFile(string Folder, string Name, string Kind)
{
    public string Path => System.IO.Path.Combine(Folder, Name);
}

/// <summary>A folder not renamed because of a running rip. Why: Ripping (it is saved there) or After (a later disc of that season).</summary>
public sealed record LeftOutFolder(string Folder, string Why);

/// <summary>
/// Names a series' episodes with the real rename-series.ps1 (carried inside this assembly), so
/// the app and the scripts can never name them differently. A preview changes nothing; a rename
/// writes rename-manifest.csv and undo-rename.ps1 beside the files first.
/// </summary>
public sealed class SeriesRenamer
{
    private const string Prefix = "scripts/";
    private readonly string _scriptRoot;
    private readonly RipConfig _config;

    public SeriesRenamer(RipConfig config) : this(config, PackedScripts.DefaultRoot) { }

    internal SeriesRenamer(RipConfig config, string scriptRoot)
    {
        _config = config;
        _scriptRoot = scriptRoot;
    }

    /// <summary>A series folder made by the app or the scripts: X:\Series\...</summary>
    public static bool IsSeriesFolder(string path) =>
        path.Split('\\', StringSplitOptions.RemoveEmptyEntries) is { Length: >= 3 } parts &&
        parts[1].Equals("Series", StringComparison.OrdinalIgnoreCase) &&
        // The renamer leaves Season 0 (extras and specials) alone
        !parts[^1].Equals("Season 0", StringComparison.OrdinalIgnoreCase);

    /// <summary>Of the folders rips are saving into, the names of the lower-numbered discs beside <paramref name="folder"/>.</summary>
    public static IReadOnlyList<string> EarlierDiscs(string folder, IEnumerable<string> saving)
    {
        static int Disc(string path) => System.Text.RegularExpressions.Regex.Match(Path.GetFileName(path.TrimEnd('\\')), @"(?i)^disc\s*(\d{1,3})$") is { Success: true } m ? int.Parse(m.Groups[1].Value) : 0;
        var season = Path.GetDirectoryName(folder.TrimEnd('\\'));
        return saving.Where(f => Disc(f) > 0 && Disc(f) < Disc(folder) && string.Equals(Path.GetDirectoryName(f.TrimEnd('\\')), season, StringComparison.OrdinalIgnoreCase))
            .Select(f => Path.GetFileName(f.TrimEnd('\\'))).ToList();
    }

    /// <param name="startEpisode">First episode number, or 0 to carry on from the earlier discs.</param>
    /// <param name="kinds">Files the user marked: original name to Episode, Extra or Special.</param>
    /// <param name="episodeNames">Put the episodes' own names, looked up at TVmaze, in the file names.</param>
    /// <param name="showId">The TVmaze series to take them from, or 0 to find it by title.</param>
    /// <param name="busy">Folders running rips are saving into: left out, with the later discs of that season.</param>
    /// <exception cref="InvalidOperationException">The script failed; the message says why.</exception>
    public async Task<RenameReport> RunAsync(string folder, bool apply, int startEpisode = 0,
        IReadOnlyDictionary<string, string>? kinds = null, CancellationToken token = default,
        bool episodeNames = false, int showId = 0, IReadOnlyCollection<string>? busy = null)
    {
        if (!Directory.Exists(folder))
            throw new InvalidOperationException($"Folder not found: {folder}");
        var script = WriteScripts();
        var exchange = Path.Combine(Path.GetTempPath(), "ripdisc-rename-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(exchange);
        try
        {
            var plan = Path.Combine(exchange, "plan.json");
            var marks = Path.Combine(exchange, "marks.json");
            var start = new ProcessStartInfo("powershell.exe")
            {
                UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true,
                RedirectStandardOutput = true, RedirectStandardError = true, WorkingDirectory = Path.GetDirectoryName(script)!
            };
            foreach (var a in new[] { "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", script, "-Path", folder.TrimEnd('\\'), "-PlanJson", plan })
                start.ArgumentList.Add(a);
            // The script names files after the series' folder; an id belongs in the folder's name only
            if (folder.Split('\\').FirstOrDefault(p => MovieFolder.WithoutId(p) != p) is { } withId)
            {
                start.ArgumentList.Add("-Title");
                start.ArgumentList.Add(MovieFolder.WithoutId(withId));
            }
            if (startEpisode > 0)
            {
                start.ArgumentList.Add("-StartEpisode");
                start.ArgumentList.Add(startEpisode.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
            if (episodeNames)
            {
                start.ArgumentList.Add("-EpisodeNames");
                start.ArgumentList.Add("-TvMazeId");
                start.ArgumentList.Add(showId.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
            if (kinds is { Count: > 0 })
            {
                await File.WriteAllTextAsync(marks, JsonSerializer.Serialize(kinds), token);
                start.ArgumentList.Add("-MarksJson");
                start.ArgumentList.Add(marks);
            }
            if (busy is { Count: > 0 })
            {
                var list = Path.Combine(exchange, "busy.json");
                await File.WriteAllTextAsync(list, JsonSerializer.Serialize(busy), token);
                start.ArgumentList.Add("-BusyJson");
                start.ArgumentList.Add(list);
            }
            if (apply)
            {
                start.ArgumentList.Add("-Apply");
                start.ArgumentList.Add("-Yes");
            }
            // PowerShell 7 puts its own module folders here, which break Windows PowerShell's
            start.Environment.Remove("PSModulePath");
            if (_config.TmdbApiKey.Length > 0)
                start.Environment["TMDB_API_KEY"] = _config.TmdbApiKey;

            using var process = Process.Start(start) ?? throw new InvalidOperationException("PowerShell did not start.");
            process.StandardInput.Close();
            var output = process.StandardOutput.ReadToEndAsync(CancellationToken.None);
            var error = process.StandardError.ReadToEndAsync(CancellationToken.None);
            try
            {
                await process.WaitForExitAsync(token);
            }
            catch (OperationCanceledException)
            {
                // Only a preview is ever cancelled (the dialog waits for a rename to finish)
                try { process.Kill(entireProcessTree: true); } catch (InvalidOperationException) { }
                throw;
            }
            var said = (await error).Trim();
            if (!File.Exists(plan))
                throw new InvalidOperationException(said.Length > 0 ? said : $"The rename script gave no answer (exit code {process.ExitCode}). {(await output).Trim()}");
            return JsonSerializer.Deserialize<RenameReport>(await File.ReadAllTextAsync(plan, CancellationToken.None))
                ?? throw new InvalidOperationException("The rename script's answer could not be read.");
        }
        catch (System.ComponentModel.Win32Exception ex)
        {
            throw new InvalidOperationException($"Windows PowerShell could not be started: {ex.Message}", ex);
        }
        catch (JsonException ex)
        {
            throw new InvalidOperationException($"The rename script's answer could not be read: {ex.Message}", ex);
        }
        finally
        {
            try { Directory.Delete(exchange, recursive: true); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }

    /// <summary>Writes the scripts out, replacing any that differ, and returns rename-series.ps1's path.</summary>
    internal string WriteScripts()
    {
        PackedScripts.Write(Prefix, _scriptRoot);
        return Path.Combine(_scriptRoot, "rename-series.ps1");
    }
}
