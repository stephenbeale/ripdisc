namespace RipDisc.Core;

public enum RipResult
{
    Success,
    Failed,
    Cancelled
}

/// <summary>
/// The rip/encode/organize/open pipeline. All user interaction goes through
/// <see cref="IRipUI"/>, so the CLI and a GUI drive the same code.
/// </summary>
public class RipPipeline
{
    private const string Step1Label = "STEP 1/4: MakeMKV rip";
    private const string Step2Label = "STEP 2/4: HandBrake encoding";

    // 4-hour safety-net timeout: generous enough to never interrupt any realistic rip (even
    // a large Blu-ray box set), but bounded enough to eventually recover from a genuinely
    // stuck MakeMKV process instead of hanging forever with no recourse.
    // A dual-layer DVD holds 8.5 GB, so a bigger title came from a Blu-ray

    private static readonly TimeSpan MakeMkvTimeout = TimeSpan.FromHours(4);

    private readonly RipOptions _options;
    private readonly RipConfig _config;
    private readonly IRipUI _ui;
    private readonly IProcessRunner _runner;
    private readonly IRipEnvironment _environment;
    private readonly StepTracker _stepTracker;
    private readonly Logger _logger;
    private string _lastWorkingDirectory = string.Empty;
    private CancellationToken _cancellationToken;

    // The files this run encoded, at their current paths. Steps 2 and 3 only ever rename,
    // move or delete files in this list: the output folder may already hold someone's
    // library (films, artwork, .nfo files), and none of that is ours to touch.
    private readonly List<string> _ownFiles = new();
    // Subtitle files saved beside the feature, and where the feature's MP4 sits in _ownFiles
    private readonly List<string> _subtitleFiles = new();
    private int _featureEncodeIndex = -1;

    // A single DVD title cannot be bigger than DVD-9 (8.5 GB, as rip-disc.ps1 counts it).
    // Settable so tests need not write 9 GB files.
    internal long DvdTitleLimitBytes { get; set; } = 9_126_805_504;

    // As in rip-disc.ps1. Settable so tests need not wait.
    internal TimeSpan StallLimit { get; set; } = TimeSpan.FromMinutes(5);
    // Reading a disc's contents can take 8 minutes on a good drive before the first file appears
    internal TimeSpan SlowStartLimit { get; set; } = TimeSpan.FromMinutes(15);
    /// <summary>How many MakeMKV programs are running, this rip's own included.</summary>
    internal Func<int> MakeMkvRunning { get; set; } = CountMakeMkv;
    internal Func<DateTime> Clock { get; set; } = () => DateTime.UtcNow;
    internal TimeSpan StallCheckEvery { get; set; } = TimeSpan.FromSeconds(5);

    private string _makemkvOutputDir;
    private string _finalOutputDir;
    private string _extrasDir;
    private readonly string _driveLetter;
    private readonly string _outputDriveLetter;
    private string _windowTitle;
    private readonly bool _isMainFeatureDisc;
    // The user chose "Film-2": a queued job must remember it, the title alone gives "Film"
    private bool _separateFolder;

    public RipPipeline(RipOptions options, RipConfig config, IRipUI ui)
        : this(options, config, ui, RipPaths.Create(options, config), new ProcessRunner(), new WindowsRipEnvironment())
    {
    }

    internal RipPipeline(RipOptions options, RipConfig config, IRipUI ui, RipPaths paths,
        IProcessRunner runner, IRipEnvironment environment)
    {
        _options = options;
        _config = config;
        _ui = ui;
        _runner = runner;
        _environment = environment;
        _stepTracker = new StepTracker();
        _logger = new Logger(config.LogDirectory, options.Title, options.Disc);

        _driveLetter = paths.DriveLetter;
        _outputDriveLetter = paths.OutputDriveLetter;
        _makemkvOutputDir = paths.MakeMkvOutputDir;
        _finalOutputDir = paths.FinalOutputDir;
        _extrasDir = paths.ExtrasDir;
        _isMainFeatureDisc = !options.Series && options.Disc == 1;

        if (options.Series)
        {
            _windowTitle = options.Title;
            if (options.HasSeasonFolder)
                _windowTitle += $" S{options.Season}";
            _windowTitle += $" Disc {options.Disc}";
        }
        else
        {
            _windowTitle = options.Title;
            if (options.Disc > 1)
                _windowTitle += "-extras";
        }
    }

    public string MakeMkvOutputDir => _makemkvOutputDir;
    public string FinalOutputDir => _finalOutputDir;

    /// <summary>Called on the pipeline's thread once the disc is ripped and the drive is free again. False when the disc did not come out.</summary>
    public Action<bool>? DiscFinished { get; init; }

    /// <summary>Whether another running rip will save in this folder, so it is not offered as free.</summary>
    public Func<string, bool>? FolderInUse { get; init; }

    /// <summary>Called when the user picks another disc number, with the new folder.</summary>
    public Action<string>? FinalFolderChanged { get; init; }

    /// <summary>
    /// The folder worth looking at once the run has ended: the finished files, or after a
    /// failure the leftovers. Null when there is none (a queued rip, nothing made yet).
    /// </summary>
    public string? FolderToOpen { get; private set; }
    public string LogFilePath => _logger.LogFilePath;

    /// <summary>What this run made or why it failed, once it has ended.</summary>
    public RipSummary Summary { get; private set; } = new();
    private string? _warning;

    public RipResult Run(CancellationToken cancellationToken = default)
    {
        _cancellationToken = cancellationToken;
        return Execute(() =>
        {
            LogSessionStart();
            if (!ConfirmStart() || !ConfirmExistingFolder())
                return RipResult.Cancelled;

            _ui.SetStatus(_windowTitle);
            ShowHeader();

            if (!Step1_MakeMKVRip())
                return RipResult.Cancelled;

            // Before the queue entry is written, so a queued job carries the corrected flag
            // Switching moves a film to the Blu-ray library, whose folder has not been asked about
            var folderBefore = _finalOutputDir;
            CheckForUnmarkedBluray();
            if (_finalOutputDir != folderBefore && !ConfirmExistingFolder())
            {
                _ui.Write($"The ripped MKV(s) are kept in {_makemkvOutputDir}", MessageKind.Warning);
                return RipResult.Cancelled;
            }

            if (!_options.Queue)
                EnsureExtrasDirectoryForNonMainDisc();

            if (_options.Queue)
            {
                // Queue mode: write job to queue file instead of encoding inline
                WriteToQueue();
                Summary = new RipSummary { Rips = 1, Queued = true, Warning = _warning };
                _ui.SetStatus($"{_windowTitle} - QUEUED");
            }
            else
            {
                // Normal mode: encode, organize, and open
                Step2_HandBrakeEncoding();
                Step3_OrganizeFiles();
                Step4_OpenDirectory();
                ShowCompletionSummary();
                _ui.SetStatus($"{_windowTitle} - DONE");
            }
            return RipResult.Success;
        });
    }

    public void SetMakeMkvOutputDir(string path)
    {
        _makemkvOutputDir = path;
    }

    /// <summary>Where the finished files go, when it is not the folder the title gives.</summary>
    public void SetFinalOutputDir(string path)
    {
        var extrasName = Path.GetFileName(_extrasDir);
        _finalOutputDir = path;
        _extrasDir = Path.Combine(path, extrasName);
    }

    public RipResult RunFromQueue(CancellationToken cancellationToken = default)
    {
        _cancellationToken = cancellationToken;
        return Execute(() =>
        {
            _logger.Log("========== QUEUE ENCODE SESSION ==========");
            _logger.Log($"Title: {_options.Title}");
            _logger.Log($"Type: {(_options.Series ? "TV Series" : "Movie")}");
            _logger.Log($"Disc: {_options.Disc}");
            if (_options.HasSeasonFolder)
                _logger.Log($"Season: {_options.Season}");
            _logger.Log($"Output: {_finalOutputDir}");

            _ui.SetStatus($"Queue: {_windowTitle}");

            if (!Directory.Exists(_makemkvOutputDir) || Directory.GetFiles(_makemkvOutputDir, "*.mkv").Length == 0)
            {
                _ui.Write($"No MKV files found in {_makemkvOutputDir}", MessageKind.Error);
                _logger.Log($"ERROR: No MKV files found in {_makemkvOutputDir}");
                Summary = new RipSummary { Problem = $"No ripped files found in {_makemkvOutputDir}" };
                return RipResult.Failed;
            }

            EnsureExtrasDirectoryForNonMainDisc();

            Step2_HandBrakeEncoding();
            Step3_OrganizeFiles();
            Step4_OpenDirectory();

            ShowCompletionSummary();
            _ui.SetStatus($"Queue: {_windowTitle} - DONE");
            return RipResult.Success;
        });
    }

    private RipResult Execute(Func<RipResult> body)
    {
        try
        {
            return body();
        }
        catch (ProcessingException ex)
        {
            StopWithError(ex.Step, ex.Message);
            return RipResult.Failed;
        }
        catch (OperationCanceledException)
        {
            StopWithError("Cancelled", "The rip was cancelled");
            return RipResult.Cancelled;
        }
        catch (Exception ex)
        {
            StopWithError("Unexpected error", ex.Message);
            return RipResult.Failed;
        }
    }

    private void WriteToQueue()
    {
        _logger.Log("QUEUE MODE: Writing encoding job to queue file...");
        _ui.Write("\n[QUEUE MODE] Adding encoding job to queue...", MessageKind.Success);

        var mkvFiles = Directory.GetFiles(_makemkvOutputDir, "*.mkv");

        var queue = new RipQueue(_config.QueueFilePath);
        var count = queue.Append(new QueueEntry
        {
            Title = _options.Title,
            Year = _options.Year,
            Folder = _options.Folder,
            Series = _options.Series,
            Season = _options.Season,
            SpecialsSeason = _options.SpecialsSeason,
            Disc = _options.Disc,
            OutputDrive = _outputDriveLetter,
            MakeMkvOutputDir = _makemkvOutputDir,
            FinalOutputDir = _separateFolder ? _finalOutputDir : null,
            Bluray = _options.Bluray,
            LibraryStyle = LibraryNaming.IsPlex(_options, _config) ? LibraryNaming.Plex : LibraryNaming.Jellyfin,
            Quality = EncodeQuality.Of(_options.Quality).Key,
            QueuedAt = DateTime.Now
        });

        _ui.Write("");
        WriteSeparator();
        _ui.Write("QUEUED!", MessageKind.Success);
        WriteSeparator();
        _ui.Write($"\nTitle: {_options.Title}");
        _ui.Write($"MKV files: {mkvFiles.Length}");
        _ui.Write($"Queue file: {queue.QueueFilePath}");
        _ui.Write($"Total jobs in queue: {count}");
        _ui.Write("");
        _ui.Write("Run 'RipDisc -processQueue' to encode all queued jobs sequentially", MessageKind.Warning);
        WriteSeparator();
        _ui.Write("");

        _logger.Log($"QUEUE MODE: Job added to queue ({count} total jobs)");
        _logger.Log($"Queue file: {queue.QueueFilePath}");
    }

    private void LogSessionStart()
    {
        _logger.Log("========== RIP SESSION STARTED ==========");
        _logger.Log($"Title: {_options.Title}");
        _logger.Log($"Type: {(_options.Series ? "TV Series" : "Movie")}");
        _logger.Log($"Disc: {_options.Disc}{((_options.Disc > 1 && !_options.Series) ? " (Special Features)" : "")}");
        if (_options.HasSeasonFolder)
            _logger.Log($"Season: {_options.Season}");
        if (_options.DriveIndex >= 0)
            _logger.Log($"Drive Index: {_options.DriveIndex}");
        else
            _logger.Log($"Drive: {_driveLetter}");
        _logger.Log($"Output Drive: {_outputDriveLetter}");
        _logger.Log($"MakeMKV Output: {_makemkvOutputDir}");
        _logger.Log($"Final Output: {_finalOutputDir}");
        _logger.Log($"Log file: {_logger.LogFilePath}");
    }

    /// <summary>Shows what is about to be ripped and asks to go ahead. False means abort.</summary>
    private bool ConfirmStart()
    {
        var driveDescription = _options.DriveIndex >= 0
            ? $"Drive Index {_options.DriveIndex} ({GetDriveHint(_options.DriveIndex)})"
            : $"Drive {_driveLetter}";

        // Validate title doesn't contain metadata that should be separate parameters
        if (!ConfirmTitle())
            return false;

        _ui.Write("");
        WriteSeparator();
        _ui.Write($"Ready to rip: {_options.Title}");

        if (_options.Series)
        {
            if (_options.HasSeasonFolder)
            {
                var seasonTag = $"S{_options.Season:D2}";
                _ui.Write($"Type: TV Series - Season {_options.Season} ({seasonTag}), Disc {_options.Disc}");
            }
            else
            {
                _ui.Write($"Type: TV Series - Disc {_options.Disc} (no season folder)");
            }
        }
        else
        {
            var discType = _options.Disc == 1 ? "Main Feature" : "Special Features";
            _ui.Write($"Type: Movie - {discType} (Disc {_options.Disc})");
        }

        _ui.Write($"Using: {driveDescription}", MessageKind.Warning);
        _ui.Write($"Output Drive: {_outputDriveLetter}", MessageKind.Warning);
        WriteSeparator();

        _ui.SetStatus("rip-disc - INPUT");
        if (_ui.Confirm("Start the rip?", defaultAnswer: true))
            return true;

        _ui.Write("Aborted.", MessageKind.Warning);
        _logger.Log("Aborted at the start confirmation");
        return false;
    }

    private bool ConfirmTitle()
    {
        var warnings = TitleValidator.GetMisplacedMetadataWarnings(_options.Title, _options.Series);
        if (warnings.Count == 0)
            return true;

        _ui.Write("");
        WriteSeparator();
        _ui.Write("WARNING: Title may contain misplaced metadata", MessageKind.Error);
        WriteSeparator();
        _ui.Write($"Title: \"{_options.Title}\"", MessageKind.Warning);
        foreach (var w in warnings)
            _ui.Write($"  ! {w}", MessageKind.Warning);

        _ui.Write("");
        _ui.Write("Expected usage:", MessageKind.Header);
        _ui.Write("  RipDisc -title \"Fargo\" -series -season 1 -disc 2");
        _ui.Write("");

        if (_ui.Confirm("Continue with this title?", defaultAnswer: false))
            return true;

        _ui.Write("Aborted. Please re-run with correct parameters.", MessageKind.Warning);
        _logger.Log("Aborted: title may contain misplaced metadata");
        return false;
    }

    /// <summary>
    /// The folder already holds videos. Nothing in it would be overwritten, but the user picks
    /// where this rip goes before the disc is read. False means cancel.
    /// </summary>
    private bool ConfirmExistingFolder()
    {
        // Disc 2+ of a film adds extras to its folder, and specials share Season 0: both expected
        var sharedSeason = _options.Series && _options.SpecialsSeason && _options.Season == 0;
        if ((!_isMainFeatureDisc && !_options.Series) || sharedSeason || !Directory.Exists(_finalOutputDir))
            return true;

        var existing = Directory.GetFiles(_finalOutputDir).Where(IsVideoFile).ToArray();
        if (existing.Length == 0)
            return true;

        _ui.Write($"{_finalOutputDir} already holds {existing.Length} video file(s)", MessageKind.Warning);
        var about = $"This folder already holds {existing.Length} video file(s):\n{_finalOutputDir}\n\n{DescribeFiles(existing)}\n\n" +
            "Files already there are never changed or replaced.";
        return _options.Series ? ChooseSeriesFolder(about) : ChooseFilmFolder(about);
    }

    private bool ChooseFilmFolder(string about)
    {
        var folder = Path.GetFileName(_finalOutputDir);
        var film = Path.GetFileName(FileHelper.GetUniqueFilePath(_finalOutputDir, $"{folder}{FeatureSuffix}.mp4"));
        var ownFolder = FreeFolder(_finalOutputDir);
        var choice = _ui.Choose($"{about}\n\nIf it is a different film with the same name, cancel and fill in the year instead.\n\nWhere should this rip go?", new[]
        {
            $"Keep both in this folder. This film is saved as {film}",
            $"Use a separate folder: {Path.GetFileName(ownFolder)}"
        });
        if (choice == 1)
        {
            SetFinalOutputDir(ownFolder);
            _separateFolder = true;
            _ui.Write($"This rip goes to {_finalOutputDir}", MessageKind.Success);
            _logger.Log($"User chose a separate folder: {_finalOutputDir}");
            return true;
        }
        return KeepBothOrCancel(choice);
    }

    private bool ChooseSeriesFolder(string about)
    {
        // The usual cause is a disc number left as it was. Only a "DiscN" name is one the renamer reads
        var parent = Path.GetDirectoryName(_finalOutputDir)!;
        var disc = _options.Disc + 1;
        while (Path.Combine(parent, $"Disc{disc}") is var next && (Directory.Exists(next) || FolderInUse?.Invoke(next) == true))
            disc++;
        var choice = _ui.Choose($"{about}\n\nIs the disc number right? Where should this rip go?", new[]
        {
            $"Save it as Disc {disc} instead, the next free disc number",
            "Keep both in this folder. A name that is taken gets a number, like -2"
        });
        if (choice != 0)
            return KeepBothOrCancel(choice == 1 ? 0 : -1);

        _logger.Log($"User chose to save this as Disc {disc} instead of Disc {_options.Disc}");
        _options.Disc = disc;
        SetFinalOutputDir(Path.Combine(parent, $"Disc{disc}"));
        FinalFolderChanged?.Invoke(_finalOutputDir);
        _windowTitle = $"{_options.Title}{(_options.HasSeasonFolder ? $" S{_options.Season}" : "")} Disc {disc}";
        _ui.Write($"This rip is now Disc {disc}: {_finalOutputDir}", MessageKind.Success);
        return true;
    }

    private bool KeepBothOrCancel(int choice)
    {
        if (choice == 0)
        {
            _logger.Log($"User chose to add this rip to the existing folder {_finalOutputDir}");
            return true;
        }
        _ui.Write("Cancelled - existing files left untouched.", MessageKind.Warning);
        _logger.Log($"Cancelled: {_finalOutputDir} already holds a video");
        return false;
    }

    /// <summary>The first of "folder-2", "folder-3"... that does not exist.</summary>
    private static string FreeFolder(string folder)
    {
        var n = 2;
        while (Directory.Exists($"{folder}-{n}") || File.Exists($"{folder}-{n}"))
            n++;
        return $"{folder}-{n}";
    }

    private static string DescribeFiles(IReadOnlyCollection<string> files)
    {
        const int most = 6;
        var lines = files.Take(most).Select(f => new FileInfo(f)).Select(f => $"  {f.Name} ({DescribeSize(f.Length)}, {f.LastWriteTime:d MMM yyyy})").ToList();
        if (files.Count > most)
            lines.Add($"  and {files.Count - most} more");
        return string.Join("\n", lines);
    }

    private static string DescribeSize(long bytes) =>
        bytes >= 100L << 20 ? $"{ToGB(bytes)} GB" : $"{Math.Ceiling(bytes / 1048576.0):0} MB";

    private string GetDriveHint(int driveIndex) => _config.GetDriveLabel(driveIndex);

    private void ShowHeader()
    {
        var contentType = _options.Series ? "TV Series" : "Movie";

        _ui.Write("");
        WriteSeparator();
        _ui.Write("DVD/Blu-ray Ripping & Encoding Script", MessageKind.Header);
        WriteSeparator();
        _ui.Write($"Title: {_options.Title}");
        _ui.Write($"Type: {contentType}");

        if (_options.DriveIndex >= 0)
            _ui.Write($"Drive Index: {_options.DriveIndex} ({GetDriveHint(_options.DriveIndex)})");
        else
            _ui.Write($"Drive: {_driveLetter}");

        _ui.Write($"Output Drive: {_outputDriveLetter}");

        if (_options.Series)
        {
            if (_options.HasSeasonFolder)
            {
                var seasonTag = $"S{_options.Season:D2}";
                _ui.Write($"Season: {_options.Season} ({seasonTag})");
            }
            else
            {
                _ui.Write("Season: (none - no season folder)");
            }
            _ui.Write($"Disc: {_options.Disc}");
        }
        else
        {
            var discSuffix = _options.Disc > 1 ? " (Special Features)" : "";
            _ui.Write($"Disc: {_options.Disc}{discSuffix}");
        }

        _ui.Write($"MakeMKV Output: {_makemkvOutputDir}");
        _ui.Write($"Final Output: {_finalOutputDir}");
        _ui.Write($"Log file: {_logger.LogFilePath}");
        WriteSeparator();
        _ui.Write("");
    }

    private void EnsureExtrasDirectoryForNonMainDisc()
    {
        if (!_isMainFeatureDisc && !_options.Series)
        {
            var driveCheck = _environment.TestDriveReady(_finalOutputDir);
            if (!driveCheck.Ready)
                throw new ProcessingException("Checking output drive", driveCheck.Message);

            Directory.CreateDirectory(_finalOutputDir);
            Directory.CreateDirectory(_extrasDir);
        }
    }

    /// <summary>Returns false if the user cancelled at the existing-directory prompt.</summary>
    private bool Step1_MakeMKVRip()
    {
        _stepTracker.SetCurrentStep(1);
        _lastWorkingDirectory = _makemkvOutputDir;
        _logger.Log("STEP 1/4: Starting MakeMKV rip...");
        _ui.Write("[STEP 1/4] Starting MakeMKV rip...", MessageKind.Success);

        // Determine disc source
        string discSource;
        if (_options.DriveIndex >= 0)
        {
            discSource = $"disc:{_options.DriveIndex}";
            _ui.Write($"Using drive index: {_options.DriveIndex} (bypasses drive enumeration)", MessageKind.Success);
        }
        else
        {
            discSource = $"dev:{_driveLetter}";
            _ui.Write($"Using drive: {_driveLetter} (may enumerate other drives)", MessageKind.Warning);
            _ui.Write("Tip: Use -DriveIndex to bypass drive enumeration", MessageKind.Detail);
        }

        // Handle existing directory
        _ui.Write($"Creating directory: {_makemkvOutputDir}", MessageKind.Warning);
        if (!HandleExistingMakeMKVDirectory())
            return false;

        // Execute MakeMKV
        // --progress=-same: MakeMKV reports "Current progress - N%, Total progress - N%" on
        // stdout, which the front ends show as a progress bar (see ToolProgress)
        var arguments = $"mkv {discSource} all \"{_makemkvOutputDir}\" --minlength=120 --progress=-same";
        _ui.Write("\nExecuting MakeMKV command...", MessageKind.Warning);
        _ui.Write($"Command: makemkvcon {arguments}", MessageKind.Detail);
        _logger.Log($"MakeMKV command: makemkvcon {arguments}");

        var (exitCode, output) = CopyTitles(discSource, arguments);

        // Check for errors
        if (exitCode != 0)
        {
            var driveHint = _options.DriveIndex >= 0 ? GetDriveHint(_options.DriveIndex) : null;
            throw new ProcessingException(Step1Label,
                MakeMkvErrorAnalyzer.AnalyzeExitError(exitCode, output, _options.DriveIndex, _driveLetter, driveHint));
        }

        // Verify files were created
        var rippedFiles = Directory.Exists(_makemkvOutputDir)
            ? Directory.GetFiles(_makemkvOutputDir, "*.mkv")
            : Array.Empty<string>();

        if (rippedFiles.Length == 0)
            throw new ProcessingException(Step1Label, MakeMkvErrorAnalyzer.AnalyzeNoFilesError(output));

        if (!ConfirmPartialSave(MakeMkvSaveSummary.Parse(output)))
            return false;

        // Show success
        _ui.Write("");
        _ui.Write("MakeMKV rip complete!", MessageKind.Success);
        _ui.Write($"Files ripped: {rippedFiles.Length}");
        _logger.Log($"STEP 1/4: MakeMKV rip complete - {rippedFiles.Length} file(s)");

        foreach (var file in rippedFiles)
        {
            var fileInfo = new FileInfo(file);
            _ui.Write($"  - {fileInfo.Name} ({ToGB(fileInfo.Length)} GB)", MessageKind.Detail);
            _logger.Log($"  Ripped: {fileInfo.Name} ({ToGB(fileInfo.Length)} GB)");
        }

        _stepTracker.CompleteCurrentStep();

        // Eject disc
        _ui.Write($"\nEjecting disc from drive {_driveLetter}...", MessageKind.Warning);
        var isOut = _environment.EjectDrive(_driveLetter);
        if (isOut)
            _ui.Write("Disc ejected successfully", MessageKind.Success);
        else
            _ui.Write($"The disc did not come out of drive {_driveLetter} - press the button on the drive", MessageKind.Warning);
        _logger.Log(isOut ? $"Disc ejected from drive {_driveLetter}" : $"Disc did not come out of drive {_driveLetter}");
        DiscFinished?.Invoke(isOut);
        return true;
    }

    /// <summary>
    /// Copies the disc in one go ("mkv all"), unless the titles' lengths show that enough of it is
    /// there twice. MakeMKV copies either everything or one title a run, so then it is stopped as
    /// it starts to copy, asked for its full title list, and run for each title that is needed.
    /// </summary>
    private (int ExitCode, string Output) CopyTitles(string discSource, string allArguments)
    {
        var lengths = new List<TimeSpan>();
        var started = Clock();
        var openTime = TimeSpan.Zero;
        var stopped = false;
        using (var stop = CancellationTokenSource.CreateLinkedTokenSource(_cancellationToken))
        {
            try
            {
                return RunMakeMkvWatched(allArguments, line =>
                {
                    if (stopped)
                        return;
                    if (DiscTitles.AddedLength(line) is { } length)
                        lengths.Add(length);
                    if (openTime == TimeSpan.Zero && ToolProgressReader.IsCopyingStart(line))
                    {
                        openTime = Clock() - started;
                        if (DiscTitles.WorthListing(lengths, _options.Series, openTime))
                        {
                            // Every start of MakeMKV looks at all drives, which can hold up a rip in another one
                            if (MakeMkvRunning() > 1)
                                _logger.Log("Some titles look repeated, but another rip is running: copying everything");
                            else
                            {
                                stopped = true;
                                stop.Cancel();
                                return;
                            }
                        }
                    }
                    _ui.WriteProcessOutput(line);
                }, stop.Token);
            }
            catch (OperationCanceledException) when (stopped && !_cancellationToken.IsCancellationRequested) { }
        }

        // The folder was empty when this rip began, so these are its own first few seconds
        foreach (var partial in Directory.GetFiles(_makemkvOutputDir, "*.mkv"))
            File.Delete(partial);
        _ui.Write("Some titles seem to be on the disc twice. Getting the full list, to copy each one once...", MessageKind.Warning);
        _logger.Log($"Titles look repeated (disc opened in {(int)openTime.TotalSeconds}s): getting the title list");

        var (listExit, list) = RunMakeMkvWatched($"-r info {discSource} --minlength=120 --progress=-same", line =>
        {
            if (DiscTitles.AsPlainProgress(line) is { } progress)
                _ui.WriteProcessOutput(progress);
        }, _cancellationToken);
        var titles = listExit == 0 ? DiscTitles.Parse(list) : Array.Empty<DiscTitle>();
        var skipped = DiscTitles.Repeats(titles, _options.Series);
        var wanted = titles.Except(skipped.Select(s => s.Title)).ToList();
        if (titles.Count != lengths.Count || !DiscTitles.SavesTime(skipped, wanted.Count - 1, openTime))
        {
            _ui.Write("Copying everything after all: the list does not show enough repeats.", MessageKind.Info);
            _logger.Log($"Copying everything: {titles.Count} title(s) listed, {skipped.Count} repeated");
            return RunMakeMkvWatched(allArguments, _ui.WriteProcessOutput, _cancellationToken);
        }

        foreach (var (title, reason) in skipped)
        {
            var line = $"Not copied: {title.Name} is {reason}";
            _ui.Write(line, MessageKind.Info);
            _logger.Log($"{line} (title {title.Id}, {ToGB(title.Bytes)} GB)");
        }
        return CopyOneByOne(discSource, wanted);
    }

    private (int ExitCode, string Output) CopyOneByOne(string discSource, IReadOnlyList<DiscTitle> wanted)
    {
        var output = new System.Text.StringBuilder();
        var total = Math.Max(1, wanted.Sum(t => t.Bytes));
        long done = 0;
        int saved = 0, failed = 0;
        foreach (var title in wanted)
        {
            var arguments = $"mkv {discSource} {title.Id} \"{_makemkvOutputDir}\" --minlength=120 --progress=-same";
            _ui.Write($"Copying title {saved + failed + 1} of {wanted.Count}: {title.Name} ({ToGB(title.Bytes)} GB)", MessageKind.Info);
            _logger.Log($"MakeMKV command: makemkvcon {arguments}");
            var before = Directory.GetFiles(_makemkvOutputDir, "*.mkv");
            var reader = new ToolProgressReader();
            var (exitCode, text) = RunMakeMkvWatched(arguments, line =>
            {
                // One bar for the whole disc: this title's share of all the bytes to copy
                if (reader.Read(line) is not { } progress)
                    _ui.WriteProcessOutput(line);
                else if (!progress.Scanning)
                    _ui.WriteProcessOutput(DiscTitles.PlainProgress((int)progress.Percent, (int)((done + title.Bytes * progress.Percent / 100) * 100 / total)));
            }, _cancellationToken);
            output.AppendLine(text);
            if (exitCode != 0)
                return (exitCode, output.ToString());

            done += title.Bytes;
            var made = Directory.GetFiles(_makemkvOutputDir, "*.mkv").Except(before).ToList();
            var summary = MakeMkvSaveSummary.Parse(text);
            if (summary.Failed > 0 || made.Count == 0)
            {
                failed++;
                continue;
            }
            saved++;
            // The name "mkv all" gives it: later steps go by the title number in it
            var name = Path.Combine(_makemkvOutputDir, Path.GetFileName(title.File));
            if (made.Count == 1 && title.File.EndsWith(".mkv", StringComparison.OrdinalIgnoreCase) && !File.Exists(name))
                File.Move(made[0], name);
        }
        output.AppendLine($"Copy complete. {saved} titles saved, {failed} failed.");
        return (0, output.ToString());
    }

    private static int CountMakeMkv()
    {
        var count = 0;
        foreach (var process in System.Diagnostics.Process.GetProcesses())
            using (process)
                if (process.ProcessName.StartsWith("makemkvcon", StringComparison.OrdinalIgnoreCase))
                    count++;
        return count;
    }

    /// <summary>Runs MakeMKV, and says so when it gets nowhere: it can hang on a drive for hours without a word.</summary>
    private (int ExitCode, string Output) RunMakeMkvWatched(string arguments, Action<string> onLine, CancellationToken cancellationToken)
    {
        var watch = new StallWatch(StallLimit, DateTime.UtcNow);
        using var stop = new ManualResetEventSlim();
        var started = DateTime.UtcNow;
        var slowStart = false;
        var checking = Task.Factory.StartNew(() =>
        {
            while (!stop.Wait(StallCheckEvery))
            {
                var bytes = StallWatch.SavedBytes(_makemkvOutputDir);
                var (idle, changed) = watch.Check(bytes, DateTime.UtcNow);
                // Creeping along: its percentages move, so it is not stalled, but nothing gets saved
                if (!slowStart && bytes == 0 && idle == null && DateTime.UtcNow - started >= SlowStartLimit)
                {
                    slowStart = true;
                    ReportSlowStart(DateTime.UtcNow - started);
                }
                if (idle is { } time)
                {
                    if (changed)
                        ReportStall(time, bytes > 0);
                    _ui.SetStalled(time);
                }
                else if (changed)
                {
                    _ui.Write("MakeMKV is working again.", MessageKind.Success);
                    _logger.Log("MakeMKV is working again");
                    _ui.SetStalled(null);
                }
            }
        }, TaskCreationOptions.LongRunning);
        try
        {
            return _runner.Run(_config.MakeMkvPath, arguments, Step1Label, line =>
            {
                watch.Line(DiscTitles.AsPlainProgress(line) ?? line, DateTime.UtcNow);
                onLine(line);
            }, MakeMkvTimeout, cancellationToken);
        }
        finally
        {
            stop.Set();
            checking.Wait();
        }
    }

    private const string TryAgainAdvice = "To try again: press Cancel, take the disc out and clean it, unplug the drive's USB lead and plug it back in, then start the rip again. Another drive may read the disc better.";

    private void ReportSlowStart(TimeSpan taken)
    {
        var minutes = Math.Max(1, (int)taken.TotalMinutes);
        _logger.Log($"VERY SLOW: nothing saved after {minutes} minute(s)");
        _ui.Write($"\nVERY SLOW: nothing has been saved after {minutes} minute(s). MakeMKV is still reading, but drive {_driveLetter} is having trouble with this disc.", MessageKind.Error);
        _ui.Write(TryAgainAdvice, MessageKind.Info);
        _ui.SetSlow();
    }

    private void ReportStall(TimeSpan idle, bool saving)
    {
        var minutes = Math.Max(1, (int)idle.TotalMinutes);
        _logger.Log($"STALLED: nothing from MakeMKV for {minutes} minute(s), {(saving ? "while saving" : "before anything was saved")}");
        _ui.Write($"\nSTALLED: MakeMKV has {(saving ? "saved nothing more" : "not saved anything, and its progress has not moved,")} for {minutes} minute(s).", MessageKind.Error);
        _ui.Write($"Drive {_driveLetter} may have stopped answering, or the disc is dirty or scratched.", MessageKind.Info);
        _ui.Write(TryAgainAdvice, MessageKind.Info);
        if (!saving)
            _ui.Write("MakeMKV looks at every drive before it starts, so trouble in another drive can hold this one up too.", MessageKind.Detail);
    }

    /// <summary>Returns false if the user cancelled the choice.</summary>
    private bool HandleExistingMakeMKVDirectory()
    {
        if (!Directory.Exists(_makemkvOutputDir))
        {
            Directory.CreateDirectory(_makemkvOutputDir);
            _ui.Write("Directory created successfully", MessageKind.Success);
            return true;
        }

        var existingFiles = Directory.GetFiles(_makemkvOutputDir);
        if (existingFiles.Length == 0)
        {
            _ui.Write("Directory exists (empty)", MessageKind.Detail);
            return true;
        }

        var size = DescribeSize(existingFiles.Sum(f => new FileInfo(f).Length));
        _ui.Write($"\n{_makemkvOutputDir} already holds {existingFiles.Length} file(s), {size}", MessageKind.Warning);
        var newDir = FreeFolder(_makemkvOutputDir);

        while (true)
        {
            var choice = _ui.Choose(
                $"The temporary folder still holds {existingFiles.Length} file(s) from an earlier rip:\n{_makemkvOutputDir}\n\n{DescribeFiles(existingFiles)}\n\n" +
                "They may be a finished rip that was never encoded.\n\nWhat should happen to them?", new[]
            {
                $"Keep them. This rip uses a new folder: {Path.GetFileName(newDir)}",
                $"Delete them ({size}) and use the folder again"
            });

            if (choice == 0)
            {
                Directory.CreateDirectory(newDir);
                _makemkvOutputDir = newDir;
                _ui.Write($"Existing files kept. Using {newDir}", MessageKind.Success);
                _logger.Log($"User kept the existing files; ripping to {newDir}");
                return true;
            }

            if (choice != 1)
            {
                _ui.Write("Cancelled - existing files left untouched.", MessageKind.Warning);
                _logger.Log("Cancelled at the existing temporary files question");
                return false;
            }

            if (!_ui.Confirm($"Delete these {existingFiles.Length} file(s) for good?\n\n{DescribeFiles(existingFiles)}\n\nThis cannot be undone.", defaultAnswer: false))
                continue; // back to the choice

            foreach (var file in existingFiles)
                File.Delete(file);
            _ui.Write($"Deleted {existingFiles.Length} existing file(s)", MessageKind.Success);
            _logger.Log($"User chose to delete {existingFiles.Length} existing file(s) in {_makemkvOutputDir}");
            return true;
        }
    }

    private void Step2_HandBrakeEncoding()
    {
        _stepTracker.SetCurrentStep(2);
        _lastWorkingDirectory = _finalOutputDir;
        _logger.Log($"HandBrake preset: {EncodeQuality.Of(_options.Quality).Preset}");
        _logger.Log("STEP 2/4: Starting HandBrake encoding...");
        _ui.Write("\n[STEP 2/4] Starting HandBrake encoding...", MessageKind.Success);

        // Check destination drive
        _ui.Write("Checking destination drive...", MessageKind.Warning);
        var driveCheck = _environment.TestDriveReady(_finalOutputDir);
        if (!driveCheck.Ready)
            throw new ProcessingException(Step2Label, driveCheck.Message);
        _ui.Write($"Destination drive {driveCheck.Drive} is ready", MessageKind.Success);

        // Create output directory
        _ui.Write($"Creating directory: {_finalOutputDir}", MessageKind.Warning);
        if (!Directory.Exists(_finalOutputDir))
        {
            Directory.CreateDirectory(_finalOutputDir);
            _ui.Write("Directory created successfully", MessageKind.Success);
        }
        else
        {
            _ui.Write("Directory already exists", MessageKind.Warning);
        }

        // Encode each MKV file
        var mkvFiles = Directory.GetFiles(_makemkvOutputDir, "*.mkv");
        var toEncode = LeaveOutRepeats(mkvFiles);
        var encodedTo = new Dictionary<string, string>();
        int fileCount = 0;

        foreach (var mkvFile in toEncode)
        {
            fileCount++;
            var mkvInfo = new FileInfo(mkvFile);
            var wantedName = Path.GetFileNameWithoutExtension(mkvFile) + ".mp4";
            // HandBrake's -o silently overwrites, so claim a name no other file or rip has
            var outputFile = FileHelper.ReserveUniqueFilePath(_finalOutputDir, wantedName);
            var outputName = Path.GetFileName(outputFile);
            if (outputName != wantedName)
            {
                _ui.Write($"{wantedName} already exists - keeping it and encoding to {outputName}", MessageKind.Warning);
                _logger.Log($"Output name taken, not overwriting: {wantedName} -> {outputName}");
            }

            _ui.Write("");
            _ui.Write($"--- Encoding file {fileCount} of {toEncode.Count} ---", MessageKind.Header);
            _ui.Write($"Input:  {mkvInfo.Name}");
            _ui.Write($"Output: {outputName}");
            _ui.Write($"Size:   {ToGB(mkvInfo.Length)} GB");
            _logger.Log($"Encoding file {fileCount} of {toEncode.Count}: {mkvInfo.Name} ({ToGB(mkvInfo.Length)} GB)");

            _ui.Write("\nExecuting HandBrake...", MessageKind.Warning);

            try
            {
                EncodeFile(mkvFile, outputFile);
            }
            catch
            {
                // Ours alone (reserved above), and incomplete. The MKV is kept.
                FileHelper.TryDelete(outputFile);
                throw;
            }
            _ownFiles.Add(outputFile);
            encodedTo[mkvFile] = outputFile;

            var outputInfo = new FileInfo(outputFile);
            _ui.Write("");
            _ui.Write($"Encoding complete: {mkvInfo.Name}", MessageKind.Success);
            _ui.Write($"Output size: {ToGB(outputInfo.Length)} GB");
            _logger.Log($"Encoded: {mkvInfo.Name} -> {outputName} ({ToGB(outputInfo.Length)} GB)");
        }

        _stepTracker.CompleteCurrentStep();
        _logger.Log($"STEP 2/4: HandBrake encoding complete - {fileCount} file(s) encoded");

        // Wait for file handles to be released
        _ui.Write("\nWaiting for file handles to be released...", MessageKind.Warning);
        _environment.WaitForFileHandles();
        _ui.Write("File handle wait complete", MessageKind.Success);

        if (_options.Bluray && _isMainFeatureDisc)
            SaveFeatureSubtitles(encodedTo);

        RemoveEncodedMkvs(mkvFiles);
    }

    /// <summary>Discs often list an episode twice, and all of them joined as one: each is encoded once.</summary>
    private IReadOnlyList<string> LeaveOutRepeats(string[] mkvFiles)
    {
        if (mkvFiles.Length < 2)
            return mkvFiles;
        _ui.Write("Checking for titles that are on the disc twice...", MessageKind.Detail);
        var repeats = RepeatedTitles.Find(mkvFiles, _options.Series);
        foreach (var repeat in repeats)
        {
            var line = $"Not encoded: {Path.GetFileName(repeat.File)} is {repeat.Reason}";
            _ui.Write(line, MessageKind.Info);
            _logger.Log(line);
        }
        return mkvFiles.Except(repeats.Select(r => r.File)).ToList();
    }

    /// <summary>
    /// Some titles failed to save. Asks before encoding what was saved; the default is to stop,
    /// keeping the saved MKVs, because the film itself may be the one missing.
    /// </summary>
    private bool ConfirmPartialSave(MakeMkvSaveSummary summary)
    {
        if (summary.Failed == 0)
            return true;
        var total = summary.Saved + summary.Failed;
        _logger.Log($"INCOMPLETE DISC: MakeMKV saved {summary.Saved} of {total} titles, {summary.Failed} failed");
        foreach (var line in summary.FailureLines)
            _logger.Log($"  MakeMKV: {line}");
        _ui.Write($"\nINCOMPLETE DISC: MakeMKV saved {summary.Saved} of {total} titles - {summary.Failed} failed.", MessageKind.Error);
        foreach (var line in summary.FailureLines)
            _ui.Write($"  {line}", MessageKind.Detail);
        var carryOn = _ui.Confirm(
            $"MakeMKV saved only {summary.Saved} of {total} titles; {summary.Failed} failed (often a dirty or scratched disc).\n\n" +
            "The film itself may be one of the failed titles.\n\n" +
            "Encode only what was saved? No = stop here (recommended): clean the disc and rip it again.",
            false);
        _logger.Log(carryOn ? "User chose to encode the titles that were saved" : "Stopped after an incomplete save");
        if (carryOn)
            _warning = $"{summary.Failed} of {total} titles on the disc could not be saved.";
        if (!carryOn)
            _ui.Write($"Stopped. The saved MKV(s) are kept in {_makemkvOutputDir}", MessageKind.Warning);
        return carryOn;
    }

    /// <summary>
    /// The MKVs are still here: offer Blu-ray handling when one is bigger than any DVD title
    /// can be and Blu-ray was not ticked. In DVD mode its subtitles would be burned in.
    /// </summary>
    private void CheckForUnmarkedBluray()
    {
        if (_options.Bluray || !Directory.Exists(_makemkvOutputDir))
            return;
        var big = Directory.GetFiles(_makemkvOutputDir, "*.mkv").Select(f => new FileInfo(f))
            .Where(f => f.Length > DvdTitleLimitBytes).OrderByDescending(f => f.Length).FirstOrDefault();
        if (big == null)
            return;

        _logger.Log($"Blu-ray not ticked, but {big.Name} is {ToGB(big.Length)} GB (more than a DVD can hold)");
        var useBluray = _ui.Confirm(
            $"This looks like a Blu-ray: {big.Name} is {ToGB(big.Length)} GB, and a DVD title cannot be bigger than 8.5 GB.\n\n" +
            "In DVD mode HandBrake burns a Blu-ray's subtitles into the picture, for good.\n\n" +
            "Switch to Blu-ray handling? (recommended: only forced subtitles burned in, the rest saved as .sup files)",
            true);
        if (useBluray)
        {
            _options.Bluray = true;
            _ui.Write("Blu-ray handling switched on for this rip.", MessageKind.Success);
            _logger.Log("Switched to Blu-ray handling (size check)");
            MoveTargetToBlurayLibrary();
        }
        else
        {
            _ui.Write("Carrying on in DVD mode - subtitles will be burned in.", MessageKind.Warning);
            _logger.Log("Stayed in DVD mode at the user's choice despite the size check");
        }
    }

    /// <summary>
    /// The folder was worked out as a DVD's before the disc said otherwise: a film goes to
    /// "Bluray" instead of "DVDs", under the same folder name. Nothing is encoded yet.
    /// </summary>
    private void MoveTargetToBlurayLibrary()
    {
        var library = Path.GetDirectoryName(_finalOutputDir);
        if (_options.Series || library == null ||
            !Path.GetFileName(library).Equals(MovieFolder.Library(bluray: false), StringComparison.OrdinalIgnoreCase))
            return;
        var extrasName = Path.GetFileName(_extrasDir);
        _finalOutputDir = Path.Combine(Path.GetDirectoryName(library)!, MovieFolder.Library(bluray: true), Path.GetFileName(_finalOutputDir));
        _extrasDir = Path.Combine(_finalOutputDir, extrasName);
        _ui.Write($"The film goes to {_finalOutputDir}", MessageKind.Info);
        _logger.Log($"Final Output changed to the Blu-ray folder: {_finalOutputDir}");
    }

    /// <summary>
    /// Copies the feature's English and forced subtitle tracks out of its MKV into .sup files
    /// beside the MP4, before the MKV is deleted. Never fails the rip: without ffmpeg/ffprobe,
    /// or if they fail, nothing is saved and the rip carries on.
    /// </summary>
    private void SaveFeatureSubtitles(IReadOnlyDictionary<string, string> encodedTo)
    {
        var feature = encodedTo.Keys.Where(File.Exists).OrderByDescending(f => new FileInfo(f).Length).FirstOrDefault();
        if (feature == null)
            return;
        var video = encodedTo[feature];
        _featureEncodeIndex = _ownFiles.IndexOf(video);

        if (string.IsNullOrEmpty(_config.FfmpegPath) || string.IsNullOrEmpty(_config.FfprobePath))
        {
            _ui.Write("Subtitle tracks not saved: ffmpeg is not installed (choco install ffmpeg)", MessageKind.Detail);
            _logger.Log("Subtitle tracks not saved: ffmpeg/ffprobe not found");
            return;
        }

        _ui.Write("\nSaving the film's subtitle tracks from the disc...", MessageKind.Warning);
        var planned = new List<string>();
        try
        {
            var (probeExit, probeOutput) = _runner.Run(_config.FfprobePath, BluraySubtitles.FfprobeArguments(feature), Step2Label,
                null, TimeSpan.FromMinutes(5), _cancellationToken);
            var keep = probeExit == 0 ? BluraySubtitles.SelectToKeep(BluraySubtitles.ParseFfprobeJson(probeOutput)) : Array.Empty<SubtitleStream>();
            if (keep.Count == 0)
            {
                _ui.Write("No subtitle tracks to save", MessageKind.Detail);
                _logger.Log("No subtitle tracks saved (none found, or ffprobe failed)");
                return;
            }

            var dir = Path.GetDirectoryName(video)!;
            var sidecars = BluraySubtitles.SidecarNames(Path.GetFileNameWithoutExtension(video), keep,
                Directory.GetFiles(dir).Select(Path.GetFileName).OfType<string>());
            planned.AddRange(sidecars.Select(s => Path.Combine(dir, s.FileName)));
            // Reading a whole Blu-ray title can take a while when the disk is busy
            var (exit, _) = _runner.Run(_config.FfmpegPath, BluraySubtitles.FfmpegArguments(feature, dir, sidecars), Step2Label,
                null, TimeSpan.FromHours(2), _cancellationToken);
            if (exit != 0)
            {
                // ffmpeg -n never wrote over a file, so these are this run's own partial files
                planned.ForEach(FileHelper.TryDelete);
                _ui.Write($"Subtitle tracks not saved: ffmpeg exited with code {exit}", MessageKind.Warning);
                _logger.Log($"Subtitle tracks not saved: ffmpeg exited with code {exit}");
                return;
            }
            _subtitleFiles.AddRange(planned.Where(p => File.Exists(p) && new FileInfo(p).Length > 0));
            _ui.Write($"Saved {_subtitleFiles.Count} subtitle track(s): {string.Join(", ", _subtitleFiles.Select(Path.GetFileName))}", MessageKind.Success);
            _logger.Log($"Saved subtitle tracks from {Path.GetFileName(feature)}: {string.Join(", ", _subtitleFiles.Select(Path.GetFileName))}");
        }
        catch (ProcessingException ex)
        {
            planned.ForEach(FileHelper.TryDelete);
            _ui.Write($"Subtitle tracks not saved: {ex.Message}", MessageKind.Warning);
            _logger.Log($"Subtitle tracks not saved: {ex.Message}");
        }
    }

    /// <summary>The saved .sup files follow the feature's final name ("Film-Feature-BluRay.eng.sup").</summary>
    private void RenameSubtitleFiles(string originalVideoPath)
    {
        if (_subtitleFiles.Count == 0 || _featureEncodeIndex < 0 || _featureEncodeIndex >= _ownFiles.Count)
            return;
        var oldBase = Path.GetFileNameWithoutExtension(originalVideoPath);
        var newBase = Path.GetFileNameWithoutExtension(_ownFiles[_featureEncodeIndex]);
        if (oldBase == newBase)
            return;
        for (var i = 0; i < _subtitleFiles.Count; i++)
        {
            var name = Path.GetFileName(_subtitleFiles[i]);
            if (!name.StartsWith(oldBase + ".", StringComparison.OrdinalIgnoreCase))
                continue;
            _subtitleFiles[i] = FileHelper.MoveToUniquePath(_subtitleFiles[i], Path.GetDirectoryName(_ownFiles[_featureEncodeIndex])!, newBase + name[oldBase.Length..]);
        }
        _logger.Log($"Subtitle files renamed to follow the film: {string.Join(", ", _subtitleFiles.Select(Path.GetFileName))}");
    }

    private void EncodeFile(string mkvFile, string outputFile)
    {
        var mkvName = Path.GetFileName(mkvFile);

        var baseArgs = $"-i \"{mkvFile}\" -o \"{outputFile}\" " +
                      $"--preset \"{EncodeQuality.Of(_options.Quality).Preset}\" " +
                      "--all-audio ";
        // Blu-ray: only the forced subtitles (foreign-language lines) are burned in. Blu-ray
        // subtitles are pictures, which MP4 cannot hold as tracks: with --all-subtitles HandBrake
        // burns one into the picture despite --subtitle-burned=none (rip-disc.ps1, PR #67).
        // The full tracks are saved as .sup files beside the film instead (SaveFeatureSubtitles).
        // DVD: every subtitle track kept as a track, none burned in.
        var argsWithSubs = baseArgs + (_options.Bluray
            ? "--subtitle scan --subtitle-burned --verbose=1"
            : "--all-subtitles --subtitle-burned=none --verbose=1");

        var (exitCode, _) = _runner.Run(_config.HandBrakePath, argsWithSubs, Step2Label,
            _ui.WriteProcessOutput, cancellationToken: _cancellationToken);

        // For Bluray: if subtitle encoding fails, retry without subtitles (PGS incompatibility).
        // HandBrake replaces the partial output, which is this run's own reserved file.
        if (exitCode != 0 && _options.Bluray)
        {
            _ui.Write("\nBluray subtitle encoding failed - retrying without subtitles...", MessageKind.Warning);
            _logger.Log($"Bluray subtitle encoding failed for {mkvName} - retrying without subtitles");

            var argsNoSubs = baseArgs + "--subtitle none --verbose=1";
            (exitCode, _) = _runner.Run(_config.HandBrakePath, argsNoSubs, Step2Label,
                _ui.WriteProcessOutput, cancellationToken: _cancellationToken);
        }

        if (exitCode != 0)
            throw new ProcessingException(Step2Label,
                $"HandBrake exited with code {exitCode} while encoding {mkvName}");

        // The reserved name is an empty file until HandBrake writes to it
        if (!File.Exists(outputFile) || new FileInfo(outputFile).Length == 0)
            throw new ProcessingException(Step2Label, $"Output file not created for {mkvName}");
    }

    /// <summary>
    /// Removes the MKVs that were just encoded, then the folder if that leaves it empty. Never
    /// recursive: a movie's Disc 2 rips into a subfolder of Disc 1's folder.
    /// </summary>
    private void RemoveEncodedMkvs(string[] mkvFiles)
    {
        if (mkvFiles.Length == 0)
        {
            _ui.Write("WARNING: No encoded files found. Keeping MakeMKV directory.", MessageKind.Error);
            _logger.Log("WARNING: No encoded files found - keeping MakeMKV directory");
            return;
        }

        _ui.Write($"\nRemoving {mkvFiles.Length} MKV file(s) from {_makemkvOutputDir}", MessageKind.Warning);
        foreach (var mkvFile in mkvFiles)
            File.Delete(mkvFile);

        if (Directory.EnumerateFileSystemEntries(_makemkvOutputDir).Any())
        {
            _ui.Write($"Folder kept, it holds other files: {_makemkvOutputDir}", MessageKind.Detail);
            _logger.Log($"Encoded MKVs removed; folder kept (holds other files): {_makemkvOutputDir}");
            return;
        }

        Directory.Delete(_makemkvOutputDir);
        _ui.Write("Temporary files removed successfully", MessageKind.Success);
        _logger.Log($"Temporary MKV directory removed: {_makemkvOutputDir}");
    }

    private void Step3_OrganizeFiles()
    {
        _stepTracker.SetCurrentStep(3);
        _lastWorkingDirectory = _finalOutputDir;
        _logger.Log("STEP 3/4: Organizing files...");
        _ui.Write("\n[STEP 3/4] Organizing files...", MessageKind.Success);

        // Every operation below uses full paths. The console app used to change the
        // process-wide current directory here; a GUI runs this on a background thread, so
        // that is gone.
        _ui.Write($"Working in: {_finalOutputDir}", MessageKind.Warning);

        if (_options.Series)
        {
            PrefixSeriesFiles();
        }
        else
        {
            var featureVideo = _featureEncodeIndex >= 0 && _featureEncodeIndex < _ownFiles.Count ? _ownFiles[_featureEncodeIndex] : null;
            PrefixMovieFiles();
            MoveOwnFilesToExtras(_isMainFeatureDisc ? RenameFeatureFile() : null);
            if (featureVideo != null)
                RenameSubtitleFiles(featureVideo);
        }

        _stepTracker.CompleteCurrentStep();
        _logger.Log("STEP 3/4: File organization complete");
    }

    /// <summary>Renames or moves one of this run's own files, never over an existing file.</summary>
    private string MoveOwnFile(string file, string destDir, string newName)
    {
        var newPath = FileHelper.MoveToUniquePath(file, destDir, newName);
        _ownFiles[_ownFiles.IndexOf(file)] = newPath;
        _ui.Write($"  - {Path.GetFileName(file)} -> {Path.GetFileName(newPath)}", MessageKind.Detail);
        return newPath;
    }

    private void PrefixSeriesFiles() => PrefixOwnFiles(_options.SeriesName, "");

    private void PrefixMovieFiles() =>
        PrefixOwnFiles(new DirectoryInfo(_finalOutputDir).Name, _isMainFeatureDisc ? "" : "Special Features-");

    private void PrefixOwnFiles(string title, string label)
    {
        _ui.Write("\nPrefixing files with title...", MessageKind.Warning);
        var filesToPrefix = _ownFiles
            .Where(f => !Path.GetFileName(f).StartsWith($"{title}-"))
            .ToArray();

        if (filesToPrefix.Length == 0)
        {
            _ui.Write("No files need prefixing", MessageKind.Detail);
            return;
        }

        foreach (var file in filesToPrefix)
            MoveOwnFile(file, _finalOutputDir, $"{title}-{label}{Path.GetFileName(file)}");
        _ui.Write("Prefixing complete", MessageKind.Success);
        _logger.Log($"Prefixed {filesToPrefix.Length} file(s) with title");
    }

    // -Bluray rips get "-Feature-BluRay" so Jellyfin can tell the Blu-ray version apart.
    private string FeatureSuffix => LibraryNaming.FeatureSuffix(LibraryNaming.IsPlex(_options, _config), _options.Bluray);

    private static readonly string[] VideoExtensions = { ".mp4", ".m4v", ".avi", ".mkv", ".mov", ".wmv" };

    private static bool IsVideoFile(string path) =>
        VideoExtensions.Contains(Path.GetExtension(path).ToLowerInvariant());

    /// <summary>
    /// Names this run's largest file as the feature ("-Feature-1" if the folder already has
    /// one). Returns its path, or null if this run made no files.
    /// </summary>
    private string? RenameFeatureFile()
    {
        var largestFile = _ownFiles
            .Select(f => new FileInfo(f))
            .OrderByDescending(f => f.Length)
            .FirstOrDefault();

        if (largestFile == null)
            return null;

        var sizeGB = ToGB(largestFile.Length);
        _ui.Write($"\nLargest file is the feature: {largestFile.Name} ({sizeGB} GB)", MessageKind.Warning);
        var newPath = MoveOwnFile(largestFile.FullName, _finalOutputDir,
            $"{new DirectoryInfo(_finalOutputDir).Name}{FeatureSuffix}{largestFile.Extension}");
        _ui.Write("Feature file renamed successfully", MessageKind.Success);
        _logger.Log($"Feature file: {largestFile.Name} -> {Path.GetFileName(newPath)} ({sizeGB} GB)");
        return newPath;
    }

    /// <summary>Moves this run's files to extras, except the feature (null = move them all).</summary>
    private void MoveOwnFilesToExtras(string? feature)
    {
        _ui.Write("\nChecking for files to move to extras...", MessageKind.Warning);
        var files = _ownFiles.Where(f => f != feature).ToArray();
        if (files.Length == 0)
        {
            _ui.Write("No files to move", MessageKind.Detail);
            return;
        }

        EnsureExtrasDirectory();
        // Numbered names ("Film-Extra01.mp4") instead of MakeMKV's "title_t01", in disc order
        var filmName = new DirectoryInfo(_extrasDir).Parent?.Name ?? _options.Title;
        foreach (var file in files.OrderBy(f => Path.GetFileName(f), StringComparer.OrdinalIgnoreCase))
            MoveOwnFile(file, _extrasDir, ExtraNames.Next(_extrasDir, filmName, Path.GetExtension(file)));
        _ui.Write("Files moved to extras", MessageKind.Success);
        _logger.Log($"Moved {files.Length} file(s) to extras");
    }

    private void EnsureExtrasDirectory()
    {
        if (!Directory.Exists(_extrasDir))
        {
            _ui.Write("Creating extras directory...", MessageKind.Warning);
            Directory.CreateDirectory(_extrasDir);
            _ui.Write("Extras directory created", MessageKind.Success);
        }
        else
        {
            _ui.Write("Extras directory already exists", MessageKind.Detail);
        }
    }

    private void Step4_OpenDirectory()
    {
        _stepTracker.SetCurrentStep(4);
        FolderToOpen = _finalOutputDir;
        if (_options.OpenFolderWhenDone)
        {
            _logger.Log("STEP 4/4: Opening directory...");
            _ui.Write("\n[STEP 4/4] Opening film directory...", MessageKind.Success);
            _ui.Write($"Opening: {_finalOutputDir}", MessageKind.Warning);
            _environment.OpenDirectory(_finalOutputDir);
        }
        else
        {
            _logger.Log("STEP 4/4: Files ready (folder not opened by the pipeline)");
            _ui.Write("\n[STEP 4/4] Files ready", MessageKind.Success);
        }
        _stepTracker.CompleteCurrentStep();
    }

    private void ShowCompletionSummary()
    {
        _ui.Write("");
        WriteSeparator();
        _ui.Write("COMPLETE!", MessageKind.Success);
        WriteSeparator();

        _ui.Write($"\nProcessed: {GetTitleSummary()}");
        _ui.Write($"Final location: {_finalOutputDir}");

        if (_options.Bluray && _isMainFeatureDisc && !_options.Series)
        {
            _ui.Write("");
            _ui.Write("--- SUBTITLES ---", MessageKind.Header);
            var saved = _subtitleFiles.Where(File.Exists).Select(Path.GetFileName).OfType<string>().ToList();
            foreach (var line in BluraySubtitles.HelpLines(_options.Title, null, saved))
                _ui.Write(line, line.StartsWith(' ') ? MessageKind.Info : MessageKind.Warning);
            _logger.Log($"Subtitles saved: {(saved.Count > 0 ? string.Join(", ", saved) : "none")}");
        }

        _stepTracker.WriteSummary(_ui);

        var made = _ownFiles.Concat(_subtitleFiles).Where(File.Exists).ToList();
        Summary = new RipSummary { Rips = 1, Files = made.Count, Bytes = made.Sum(f => new FileInfo(f).Length), Warning = _warning };

        // File summary
        _ui.Write("");
        _ui.Write("--- FILE SUMMARY ---", MessageKind.Header);
        var finalFiles = Directory.GetFiles(_finalOutputDir, "*", SearchOption.AllDirectories);
        var totalSize = finalFiles.Sum(f => new FileInfo(f).Length);
        var totalSizeGB = ToGB(totalSize);

        _ui.Write($"  Total files: {finalFiles.Length}");
        _ui.Write($"  Total size: {totalSizeGB} GB");
        _ui.Write($"  Log file: {_logger.LogFilePath}");
        WriteSeparator();
        _ui.Write("");

        _logger.Log("========== RIP SESSION COMPLETE ==========");
        _logger.Log($"Final location: {_finalOutputDir}");
        _logger.Log($"Total files: {finalFiles.Length}");
        _logger.Log($"Total size: {totalSizeGB} GB");
        foreach (var file in finalFiles)
        {
            var fileInfo = new FileInfo(file);
            _logger.Log($"  {fileInfo.Name} ({ToGB(fileInfo.Length)} GB)");
        }
    }

    private string GetTitleSummary()
    {
        var contentType = _options.Series ? "TV Series" : "Movie";
        var summary = $"{contentType}: {_options.Title}";

        if (_options.Series)
        {
            if (_options.HasSeasonFolder)
                summary += $" - Season {_options.Season}, Disc {_options.Disc}";
            else
                summary += $" - Disc {_options.Disc}";
        }
        else if (_options.Disc > 1)
        {
            summary += " (Disc " + _options.Disc + " - Special Features)";
        }

        return summary;
    }

    private void StopWithError(string step, string message)
    {
        _ui.SetStatus($"{_windowTitle} - ERROR");
        Summary = new RipSummary { Problem = message };

        // Log the error
        _logger.Log("========== ERROR ==========");
        _logger.Log($"Failed at: {step}");
        _logger.Log($"Message: {message}");

        if (_stepTracker.CompletedSteps.Count > 0)
        {
            var completed = string.Join(", ",
                _stepTracker.CompletedSteps.Select(s => $"Step {s.Number}: {s.Name}"));
            _logger.Log($"Completed steps: {completed}");
        }
        else
        {
            _logger.Log("Completed steps: (none)");
        }

        var remaining = _stepTracker.GetRemainingSteps();
        if (remaining.Count > 0)
        {
            var remainingStr = string.Join(", ",
                remaining.Select(s => $"Step {s.Number}: {s.Name}"));
            _logger.Log($"Remaining steps: {remainingStr}");
        }

        _logger.Log($"Log file: {_logger.LogFilePath}");

        // Display error
        _ui.Write("");
        WriteSeparator();
        _ui.Write("FAILED!", MessageKind.Error);
        WriteSeparator();

        _ui.Write($"\nProcessing: {GetTitleSummary()}");
        _ui.Write("");
        _ui.Write($"Error at: {step}", MessageKind.Error);
        _ui.Write($"Message: {message}", MessageKind.Error);

        _stepTracker.WriteSummary(_ui, showRemaining: true);

        // Determine which directory to open
        string? directoryToOpen = null;
        if (!string.IsNullOrEmpty(_lastWorkingDirectory) && Directory.Exists(_lastWorkingDirectory))
            directoryToOpen = _lastWorkingDirectory;
        else if (Directory.Exists(_makemkvOutputDir))
            directoryToOpen = _makemkvOutputDir;
        else if (Directory.Exists(_finalOutputDir))
            directoryToOpen = _finalOutputDir;

        // Show manual steps
        ShowManualSteps(remaining);

        // Open directory
        if (directoryToOpen != null)
        {
            _ui.Write("");
            FolderToOpen = directoryToOpen;
            _ui.Write(_options.OpenFolderWhenDone ? "--- OPENING DIRECTORY ---" : "--- LEFTOVER FILES ---", MessageKind.Header);
            _ui.Write($"{(_options.OpenFolderWhenDone ? "Opening" : "Folder")}: {directoryToOpen}", MessageKind.Warning);
            _ui.Write("(This is where leftover/partial files may be located)", MessageKind.Detail);
            if (_options.OpenFolderWhenDone)
                _environment.OpenDirectory(directoryToOpen);
        }

        _ui.Write($"\nLog file: {_logger.LogFilePath}", MessageKind.Warning);
        _ui.Write("");
        WriteSeparator();
        _ui.Write("Please complete the remaining steps manually", MessageKind.Error);
        WriteSeparator();
        _ui.Write("");
    }

    private void ShowManualSteps(List<ProcessingStep> remainingSteps)
    {
        _ui.Write("");
        _ui.Write("--- MANUAL STEPS NEEDED ---", MessageKind.Header);

        foreach (var step in remainingSteps)
        {
            switch (step.Number)
            {
                case 1:
                    _ui.Write("  - Re-run MakeMKV to rip the disc", MessageKind.Warning);
                    break;
                case 2:
                    _ui.Write("  - Encode MKV files with HandBrake", MessageKind.Warning);
                    if (Directory.Exists(_makemkvOutputDir))
                        _ui.Write($"    MKV files location: {_makemkvOutputDir}", MessageKind.Detail);
                    break;
                case 3:
                    _ui.Write("  - Rename files to proper format", MessageKind.Warning);
                    if (_options.Series)
                    {
                        _ui.Write($"    Format: {_options.Title}-originalname.mp4", MessageKind.Detail);
                    }
                    else if (_options.Disc == 1)
                    {
                        _ui.Write($"    Format: {_options.Title}{FeatureSuffix}.mp4 (largest file)", MessageKind.Detail);
                        _ui.Write($"    Move extras to: {_extrasDir}", MessageKind.Detail);
                    }
                    else
                    {
                        _ui.Write($"    Format: {_options.Title}-Special Features-originalname.mp4", MessageKind.Detail);
                        _ui.Write($"    Move all files to: {_extrasDir}", MessageKind.Detail);
                    }
                    break;
                case 4:
                    _ui.Write("  - Open output directory to verify files", MessageKind.Warning);
                    break;
            }
        }
    }

    private void WriteSeparator() => _ui.Write("========================================", MessageKind.Header);

    private static double ToGB(long bytes) => Math.Round(bytes / (1024.0 * 1024.0 * 1024.0), 2);
}

public class ProcessingException : Exception
{
    public string Step { get; }

    public ProcessingException(string step, string message) : base(message)
    {
        Step = step;
    }
}
