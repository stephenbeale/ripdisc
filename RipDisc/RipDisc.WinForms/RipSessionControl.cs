using RipDisc.Core;

namespace RipDisc.WinForms;

/// <summary>
/// One rip, shown in its own tab of <see cref="MainForm"/>: the same options as RipDisc.exe,
/// a log of everything the pipeline prints, and Cancel wired to the pipeline's
/// CancellationToken. Any number of these run side by side; <see cref="RunClaims"/> stops
/// two of them using the same disc drive, title or encode queue.
/// </summary>
public class RipSessionControl : UserControl, ITabSession
{
    private const int MaxLogChars = 2_000_000;

    private readonly RipConfig _config;

    private readonly TextBox _title = new() { Width = 320 };
    private readonly TextBox _year = new() { Width = 50, MaxLength = 4 };
    private readonly Button _lookUp = new() { Text = "Look up...", AutoSize = true };
    // Matches from IMDb, filled by itself when a disc's title is read
    private readonly ComboBox _suggested = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 450 };
    private readonly Button _useSuggestion = new() { Text = "Use", AutoSize = true, Enabled = false };
    private CancellationTokenSource? _searchCancellation;
    private readonly CheckBox _series = new() { Text = "TV series", AutoSize = true };
    // Season 1 by default; 0 is Jellyfin's extras/specials season; None is a series with no season folders
    private readonly ComboBox _season = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 170, Enabled = false };
    private readonly NumericUpDown _disc = new() { Minimum = 1, Maximum = 99, Value = 1, Width = 60 };
    private readonly ComboBox _drive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly ComboBox _outputDrive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly LinkLabel _makeDefaultOutput = new() { AutoSize = true, Margin = new Padding(8, 7, 3, 0) };
    private readonly CheckBox _queue = new() { Text = "Queue the encode (rip now, encode later)", AutoSize = true };
    private readonly CheckBox _bluray = new() { Text = "Blu-ray (subtitles are not burned in)", AutoSize = true };

    // Read when the rip ends, so it stays enabled and can be changed while one runs
    // Film file naming for the media server; saved to ripdisc-config.json (the scripts read it too)
    private readonly ComboBox _libraryStyle = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 330 };
    private readonly CheckBox _openWhenDone = new() { Text = "Open the folder when finished", AutoSize = true };

    private readonly Button _start = new() { Text = "Start rip", AutoSize = true, MinimumSize = new Size(110, 32) };
    private readonly Button _processQueue = new() { Text = "Process queue", AutoSize = true, MinimumSize = new Size(110, 32) };
    private readonly Button _cancel = new() { Text = "Cancel", AutoSize = true, MinimumSize = new Size(110, 32), Enabled = false };
    private readonly Button _saveDefaults = new() { Text = "Save as defaults", AutoSize = true, MinimumSize = new Size(110, 32) };
    private readonly Button _openLogs = new() { Text = "Open logs", AutoSize = true, MinimumSize = new Size(110, 32) };
    private readonly Button _fromDisc = new() { Text = "From disc", AutoSize = true };
    private readonly ToolTip _tips = new();
    // Where the files will go, redrawn as the form changes (OutputPreview)
    private readonly Label _preview = new()
    {
        AutoSize = true, Font = new Font("Consolas", 9.5f), ForeColor = Color.FromArgb(40, 40, 40), Margin = new Padding(3, 4, 3, 2)
    };
    private readonly System.Windows.Forms.Timer _previewTimer = new() { Interval = 300 };
    private int _previewRequest;

    private readonly RichTextBox _log = new()
    {
        Dock = DockStyle.Fill, ReadOnly = true, BackColor = Color.FromArgb(24, 24, 24),
        ForeColor = Color.Gainsboro, Font = new Font("Consolas", 11f), WordWrap = true,
        BorderStyle = BorderStyle.None
    };

    private readonly ProgressBar _progressBar = new()
    {
        Anchor = AnchorStyles.Left | AnchorStyles.Right, Style = ProgressBarStyle.Continuous, Maximum = 1000,
        Height = 22, Margin = new Padding(0, 2, 0, 0)
    };
    // AutoSize with a maximum width: a long line wraps onto a second line instead of being cut off
    private readonly Label _progressText = new()
    {
        AutoSize = true, Font = new Font("Segoe UI", 10.5f), Text = "", Margin = new Padding(0, 4, 0, 2)
    };
    private TableLayoutPanel _progressPanel = null!;
    // Not _progressPanel.Visible: that reads false while another tab is in front
    private bool _hasProgress;

    // Progress state for the current run: when each tool started, and which encode is running
    private ProgressTool? _progressTool;
    private DateTime _progressToolStarted;
    private int _encodeFile = 1;
    // Encode time as a multiple of rip time, from past logs (RipTimeHistory); null until read
    private double? _encodeRatio;
    private bool _ripIsBluray;
    private DateTime _encodingStarted;
    private int _encodeFiles = 1;
    private static readonly System.Text.RegularExpressions.Regex EncodeFileLine =
        new(@"Encoding file (\d+) of (\d+)", System.Text.RegularExpressions.RegexOptions.Compiled);

    private readonly ToolStripStatusLabel _statusLabel = new() { Text = "Ready", Spring = true, TextAlign = ContentAlignment.MiddleLeft };

    private CancellationTokenSource? _cancellation;
    private readonly RunClaims _claims;
    private RipResult? _lastResult;
    private bool _queueRun;

    /// <summary>Raised when the tab's caption should change (title typed, progress, rip started or finished).</summary>
    public event EventHandler? CaptionChanged;
    /// <summary>Raised when a rip or queue run starts or ends.</summary>
    public event EventHandler? RunningChanged;
    /// <summary>Raised when this tab's disc is done with, though its encode still runs.</summary>
    public event EventHandler? DriveFreed;
    /// <summary>Raised before a question is shown, so the window can bring this tab to the front.</summary>
    public event EventHandler? AttentionNeeded;

    /// <summary>How this tab is named in messages from other tabs ("tab 2").</summary>
    public string TabName { get; set; } = "another tab";
    public bool IsRunning => _cancellation != null;
    public Button StartButton => _start;

    // Title text the app filled in from a disc label; a title the user typed is never replaced
    private string? _autoTitle;
    // Year taken from a lookup: dropped when the title is edited afterwards, a typed year is kept
    private string? _lookedUpYear;
    private bool _refreshingDrives;
    private bool _refreshAgain;
    private bool _suppressDriveChanged;

    private static readonly TimeSpan DriveReadTimeout = TimeSpan.FromSeconds(3);

    public RipSessionControl(RunClaims claims)
    {
        _claims = claims;
        _config = RipConfig.Load();
        // The app's own saved defaults win over the config the scripts share
        var saved = AppSettings.Load(AppSettings.DefaultPath);
        if (SafeNormalize(saved.DiscDrive) is { } discDrive)
            _config.DefaultInputDrive = discDrive;
        if (SafeNormalize(saved.OutputDrive) is { } outputDrive)
            _config.DefaultOutputDrive = outputDrive;
        _queue.Checked = saved.QueueEncode;
        Dock = DockStyle.Fill;

        BuildLayout();
        FillDrives();

        _season.Items.Add(new SeasonChoice(null, "None (no season folder)"));
        _season.Items.Add(new SeasonChoice(0, "0 (extras/specials)"));
        for (var n = 1; n <= 99; n++)
            _season.Items.Add(new SeasonChoice(n, n.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        SelectSeason(1);
        _series.CheckedChanged += (_, _) => { _season.Enabled = _series.Checked; _year.Enabled = !_series.Checked; };
        _drive.SelectedIndexChanged += (_, _) => { if (!_suppressDriveChanged) FillFromDisc(userAsked: false); };
        _fromDisc.Click += (_, _) => FillFromDisc(userAsked: true);
        _tips.SetToolTip(_fromDisc, "Fill the title (and season/disc for a series) from the disc's label");
        _lookUp.Click += (_, _) => LookUpTitle();
        _tips.SetToolTip(_lookUp, "Find the title and year on IMDb");
        _tips.SetToolTip(_year, "A film's year, for a \"Title (Year)\" folder. Empty: no year");
        _title.TextChanged += (_, _) =>
        {
            if (_lookedUpYear != null && _year.Text == _lookedUpYear)
                _year.Text = "";
            _lookedUpYear = null;
        };
        _title.TextChanged += (_, _) => { if (!IsRunning) CaptionChanged?.Invoke(this, EventArgs.Empty); };
        Load += async (_, _) => await RefreshOpticalDrivesAsync();
        _start.Click += async (_, _) => await StartRipAsync();
        _processQueue.Click += async (_, _) => await ProcessQueueAsync();
        _cancel.Click += (_, _) => CancelRun();
        _openWhenDone.Checked = saved.OpenFolderWhenDone;
        _libraryStyle.Items.AddRange(new object[] { JellyfinChoice, PlexChoice });
        _libraryStyle.SelectedItem = _config.PlexStyle ? PlexChoice : JellyfinChoice;
        _tips.SetToolTip(_libraryStyle, "How a film's files are named. Plex does not recognise \"extras\" or \"-Feature\"; Jellyfin reads Plex's \"Other\" folder too. Series are named the same either way.");
        _libraryStyle.SelectionChangeCommitted += (_, _) => ChangeLibraryStyle();
        // Typing waits 0.3 s, so the output drive (maybe asleep) is not asked on every key
        _previewTimer.Tick += async (_, _) => { _previewTimer.Stop(); await UpdatePreviewAsync(); };
        foreach (var box in new Control[] { _title, _year })
            box.TextChanged += (_, _) => { _previewTimer.Stop(); _previewTimer.Start(); };
        _series.CheckedChanged += (_, _) => _previewTimer.Start();
        _season.SelectedIndexChanged += (_, _) => _previewTimer.Start();
        _disc.ValueChanged += (_, _) => _previewTimer.Start();
        _outputDrive.SelectedIndexChanged += (_, _) => _previewTimer.Start();
        _queue.CheckedChanged += (_, _) => _previewTimer.Start();
        _bluray.CheckedChanged += (_, _) => _previewTimer.Start();
        Disposed += (_, _) => _previewTimer.Dispose();
        _previewTimer.Start();
        _openWhenDone.CheckedChanged += (_, _) =>
            AppSettings.Update(AppSettings.DefaultPath, s => s.OpenFolderWhenDone = _openWhenDone.Checked);
        _saveDefaults.Click += (_, _) => SaveDefaults();
        _tips.SetToolTip(_saveDefaults, "Start new tabs with this disc drive, output drive and queue choice");
        _tips.SetToolTip(_openWhenDone, "Off: asks whether to open the folder once the rip has finished");
        _openLogs.Click += (_, _) => OpenFolder(_config.LogDirectory);

        AppendLog(_config.SourcePath != null
            ? $"Config: {_config.SourcePath}"
            : $"No {RipConfig.FileName} found - using defaults (temp folder {_config.TempRoot}).", MessageKind.Detail);
        if (!File.Exists(_config.MakeMkvPath))
            AppendLog($"MakeMKV not found at '{_config.MakeMkvPath}'. Set makemkvPath in {RipConfig.FileName}.", MessageKind.Warning);
        if (!File.Exists(_config.HandBrakePath))
            AppendLog($"HandBrakeCLI not found at '{_config.HandBrakePath}'. Set handbrakePath in {RipConfig.FileName}.", MessageKind.Warning);
    }

    private void BuildLayout()
    {
        var fields = new TableLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Padding = new Padding(10, 10, 10, 4)
        };
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        void AddRow(string label, Control control, bool top = false)
        {
            fields.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = top ? AnchorStyles.Left | AnchorStyles.Top : AnchorStyles.Left, Margin = new Padding(3, 7, 10, 3) });
            fields.Controls.Add(control);
        }

        var seriesRow = Flow(_series, new Label { Text = "Season:", AutoSize = true, Margin = new Padding(16, 6, 3, 0) }, _season);
        AddRow("Title:", Flow(_title, new Label { Text = "Year:", AutoSize = true, Margin = new Padding(8, 7, 3, 0) }, _year, _lookUp, _fromDisc));
        AddRow("Suggested:", Flow(_suggested, _useSuggestion));
        _useSuggestion.Click += (_, _) => UseSuggestion();
        _suggested.SelectedIndexChanged += (_, _) => _useSuggestion.Enabled = _suggested.SelectedItem is TitleCandidate && _cancellation == null;
        _tips.SetToolTip(_useSuggestion, "Put the suggested title and year in the boxes above");
        ShowSuggestionText("(fills in when a disc is read - or press Look up...)");
        AddRow("Type:", seriesRow);
        AddRow("Disc:", _disc);
        AddRow("Disc drive:", _drive);
        AddRow("Output drive:", Flow(_outputDrive, _makeDefaultOutput));
        _outputDrive.SelectedIndexChanged += (_, _) => UpdateMakeDefaultOutput();
        _makeDefaultOutput.LinkClicked += (_, _) => MakeOutputDriveDefault();
        AddRow("", Flow(_queue, _bluray));
        AddRow("Library:", _libraryStyle);
        AddRow("", _openWhenDone);
        AddRow("Saved as:", _preview, top: true);

        var buttons = Flow(_start, _cancel, _processQueue, _openLogs, _saveDefaults);
        buttons.Dock = DockStyle.Top;
        buttons.Padding = new Padding(10, 0, 10, 8);

        var logPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 0, 10, 0) };
        logPanel.Controls.Add(_log);

        // Progress bar with a line of text above it; shown only while a rip or encode runs
        _progressPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, RowCount = 2,
            Padding = new Padding(10, 0, 10, 8), Visible = false
        };
        _progressPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        _progressPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _progressPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _progressPanel.Controls.Add(_progressText, 0, 0);
        _progressPanel.Controls.Add(_progressBar, 0, 1);
        _progressPanel.Resize += (_, _) =>
            _progressText.MaximumSize = new Size(Math.Max(100, _progressPanel.ClientSize.Width - _progressPanel.Padding.Horizontal), 0);

        var status = new StatusStrip();
        status.Items.Add(_statusLabel);

        Controls.Add(logPanel);
        Controls.Add(_progressPanel);
        Controls.Add(buttons);
        Controls.Add(fields);
        Controls.Add(status);
    }

    private static FlowLayoutPanel Flow(params Control[] controls)
    {
        var panel = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
        panel.Controls.AddRange(controls);
        return panel;
    }

    private void FillDrives()
    {
        var defaultInput = SafeNormalize(_config.DefaultInputDrive);
        var defaultOutput = SafeNormalize(_config.DefaultOutputDrive);

        foreach (var drive in DriveInfo.GetDrives())
        {
            var letter = SafeNormalize(drive.Name);
            if (letter == null)
                continue;

            if (drive.DriveType is DriveType.Fixed or DriveType.Removable or DriveType.Network)
                _outputDrive.Items.Add(new DriveItem(letter, DescribeDisk(drive), null));
        }

        SelectOrAdd(_outputDrive, defaultOutput);
        UpdateMakeDefaultOutput();
    }

    private static void SelectOrAdd(ComboBox combo, string? letter)
    {
        if (letter != null)
        {
            var match = combo.Items.Cast<DriveItem>().FirstOrDefault(d => d.Letter.Equals(letter, StringComparison.OrdinalIgnoreCase));
            if (match == null)
            {
                match = new DriveItem(letter, $"{letter} (not connected)", null, Missing: true);
                combo.Items.Insert(0, match);
            }
            combo.SelectedItem = match;
        }
        else if (combo.Items.Count > 0)
        {
            combo.SelectedIndex = 0;
        }
    }

    /// <summary>
    /// Re-reads the optical drives and their disc labels, keeping the selected drive, then
    /// fills the title from the selected disc. Each drive is read off the UI thread with a
    /// time limit: a drive retrying bad sectors for another rip can take a long time to answer.
    /// </summary>
    public async Task RefreshOpticalDrivesAsync()
    {
        if (_refreshingDrives)
        {
            _refreshAgain = true;
            return;
        }
        _refreshingDrives = true;
        try
        {
            do
            {
                _refreshAgain = false;
                var drives = DriveInfo.GetDrives().Where(d => d.DriveType == DriveType.CDRom).ToList();
                // Drives another rip is using are never read: even a label read can disturb a rip
                var busy = await GetBusyDrivesAsync();
                var reads = drives.Select(d => ReadOpticalAsync(d, busy)).ToList();
                var items = await Task.WhenAll(reads);
                if (IsDisposed)
                    return;

                var selected = (_drive.SelectedItem as DriveItem)?.Letter ?? SafeNormalize(_config.DefaultInputDrive);
                _suppressDriveChanged = true;
                try
                {
                    _drive.Items.Clear();
                    foreach (var item in items.Where(i => i != null))
                        _drive.Items.Add(item!);
                    SelectOrAdd(_drive, selected);
                    // A running tab keeps showing the drive it is ripping
                    if (!IsRunning)
                        _drive.SelectedIndex = Core.FreeDrive.Pick(_drive.Items.Cast<DriveItem>().Select(d => d.Use).ToList(), _drive.SelectedIndex);
                }
                finally
                {
                    _suppressDriveChanged = false;
                }
                FillFromDisc(userAsked: false);
                foreach (var slow in items.Where(i => i?.LateRead != null))
                    _ = UseLateReadAsync(slow!);
            }
            while (_refreshAgain && !IsDisposed);
        }
        finally
        {
            _refreshingDrives = false;
        }
    }

    /// <summary>
    /// A disc still spinning up can take longer than <see cref="DriveReadTimeout"/>. The read
    /// carries on, so show its answer when it comes instead of leaving the drive as not
    /// answering. The drive is not read again. Ignored if the list was refreshed meanwhile.
    /// </summary>
    private async Task UseLateReadAsync(DriveItem waiting)
    {
        var answer = await waiting.LateRead!;
        if (IsDisposed || answer == null)
            return;
        for (var i = 0; i < _drive.Items.Count; i++)
        {
            if (!ReferenceEquals(_drive.Items[i], waiting))
                continue;
            var selected = _drive.SelectedIndex;
            _suppressDriveChanged = true;
            try
            {
                _drive.Items[i] = answer;
                _drive.SelectedIndex = selected;
            }
            finally
            {
                _suppressDriveChanged = false;
            }
            if (i == selected)
                FillFromDisc(userAsked: false);
            return;
        }
    }

    private static async Task<DriveItem?> ReadOpticalAsync(DriveInfo drive, BusyState busy)
    {
        var letter = SafeNormalize(drive.Name);
        if (letter == null)
            return null;
        if (busy.Drives.Contains(letter, StringComparer.OrdinalIgnoreCase))
            return new DriveItem(letter, $"{letter} (busy - another rip is using it)", null, DiscKind.Unknown, Busy: true);
        // A MakeMKV rip whose drive is not known could be reading this one: do not read it
        if (busy.UnknownMakeMkvRips > 0)
            return new DriveItem(letter, $"{letter} (not read - a MakeMKV rip is running, drive not known)", null, DiscKind.Unknown, Unsure: true);

        Task<DriveItem?> read = Task.Run<DriveItem?>(() =>
        {
            try
            {
                if (!drive.IsReady)
                    return new DriveItem(letter, $"{letter} (no disc)", null);
                var kind = DiscType.Detect(drive.RootDirectory.FullName, drive.VolumeLabel);
                var what = kind switch
                {
                    DiscKind.AudioCd => " - music CD (Music tab)",
                    DiscKind.Bluray => " - Blu-ray",
                    DiscKind.Dvd => " - DVD",
                    _ => ""
                };
                return new DriveItem(letter, $"{letter} [{drive.VolumeLabel}]{what}", drive.VolumeLabel, kind);
            }
            catch (IOException) { return new DriveItem(letter, letter, null); }
            catch (UnauthorizedAccessException) { return new DriveItem(letter, letter, null); }
        });
        var finished = await Task.WhenAny(read, Task.Delay(DriveReadTimeout));
        return finished == read ? read.Result : new DriveItem(letter, $"{letter} (still reading the disc...)", null, LateRead: read);
    }

    /// <summary>
    /// Drives another rip is using, found without touching any drive (see <see cref="BusyDrives"/>):
    /// ripaudio's claims, each cyanrip's "-d X:", and each MakeMKV rip's drive from its log.
    /// Gives up on the process list after a few seconds and returns what it has: the claims
    /// alone when Windows is slow to list processes.
    /// </summary>
    private async Task<BusyState> GetBusyDrivesAsync()
    {
        var claimed = await Task.Run(() => BusyDrives.ClaimedDrives(BusyDrives.DefaultClaimDirectory, BusyDrives.ProcessStartTime));
        var logDirectory = _config.LogDirectory;
        var fromProcesses = Task.Run(() =>
        {
            try
            {
                using var searcher = new System.Management.ManagementObjectSearcher(
                    "SELECT Name, CommandLine FROM Win32_Process WHERE Name = 'cyanrip.exe' OR Name LIKE 'makemkvcon%'");
                using var results = searcher.Get();
                var processes = results.Cast<System.Management.ManagementObject>()
                    .Select(o => (Name: (o["Name"] as string) ?? "", CommandLine: o["CommandLine"] as string))
                    .ToList();
                var cyanrip = BusyDrives.CyanripDrives(processes
                    .Where(p => p.Name.Equals("cyanrip.exe", StringComparison.OrdinalIgnoreCase)).Select(p => p.CommandLine));
                var makeMkv = BusyDrives.MakeMkvBusyDrives(processes
                    .Where(p => p.Name.StartsWith("makemkvcon", StringComparison.OrdinalIgnoreCase)).Select(p => p.CommandLine),
                    logDirectory, TimeSpan.FromDays(3), DateTime.Now);
                return new BusyState(cyanrip.Concat(makeMkv.Drives).ToList(), makeMkv.UnknownRips);
            }
            catch (Exception ex) when (ex is System.Management.ManagementException or System.Runtime.InteropServices.COMException or UnauthorizedAccessException)
            {
                return new BusyState(Array.Empty<string>(), RunningMakeMkvCount());
            }
        });
        var finished = await Task.WhenAny(fromProcesses, Task.Delay(TimeSpan.FromSeconds(4)));
        // Windows too slow to say which drives: a running MakeMKV still means no drive is safe to read
        var found = finished == fromProcesses ? fromProcesses.Result : new BusyState(Array.Empty<string>(), RunningMakeMkvCount());
        // Drives other tabs of this window are ripping count as busy too
        var otherTabs = _claims.DrivesInUse(except: this);
        return new BusyState(claimed.Concat(found.Drives).Concat(otherTabs).Distinct(StringComparer.OrdinalIgnoreCase).ToList(), found.UnknownMakeMkvRips);
    }

    private static int RunningMakeMkvCount()
    {
        var running = System.Diagnostics.Process.GetProcesses();
        try { return running.Count(p => p.ProcessName.StartsWith("makemkvcon", StringComparison.OrdinalIgnoreCase)); }
        finally { foreach (var p in running) p.Dispose(); }
    }

    private sealed record BusyState(IReadOnlyList<string> Drives, int UnknownMakeMkvRips);

    /// <summary>
    /// Puts the selected disc's cleaned label in the title box, and its season/disc numbers
    /// in the series fields. Automatic fills (drive picked, disc inserted) never replace a
    /// title the user typed; the From disc button always does.
    /// </summary>
    private void FillFromDisc(bool userAsked)
    {
        if (_cancellation != null)
            return;

        var item = _drive.SelectedItem as DriveItem;
        if (item?.Busy == true)
        {
            _statusLabel.Text = $"{item.Letter} is busy - another rip is using it. Pick another drive.";
            if (userAsked)
                MessageBox.Show(this, $"{item.Letter} is busy - another rip (another tab, MakeMKV, ripaudio or cyanrip) is using it, so RipDisc does not read it. Pick another drive, or wait until that rip finishes.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (item?.Unsure == true)
        {
            _statusLabel.Text = $"{item.Letter} not read - a MakeMKV rip is running and its drive is not known.";
            if (userAsked)
                MessageBox.Show(this, $"A MakeMKV rip is running and RipDisc cannot tell which drive it is using, so {item.Letter} is not read in case it is that one. Type the title yourself, or wait until that rip finishes.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (item?.LateRead != null)
        {
            _statusLabel.Text = $"{item.Letter} is still reading its disc - the title fills in when it answers.";
            if (userAsked)
                MessageBox.Show(this, $"{item.Letter} is still reading its disc. The title fills in by itself when the drive answers. If it never does, eject the disc and put it back in, or type the title.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (item?.Kind == DiscKind.AudioCd)
        {
            _statusLabel.Text = $"{item.Letter} holds a music CD - press From disc to rip it in a Music tab";
            if (userAsked)
                OfferRipAudio(item);
            return;
        }
        // The disc itself says which it is; a wrong tick burns every subtitle into the picture
        if (item?.Kind is DiscKind.Bluray or DiscKind.Dvd)
            _bluray.Checked = item.Kind == DiscKind.Bluray;
        var info = DiscLabel.Clean(item?.Label);
        if (info == null)
        {
            if (userAsked)
            {
                var why = item?.Label == null ? "There is no readable disc in that drive."
                    : $"The disc label \"{item.Label}\" does not name the title.";
                MessageBox.Show(this, why + " Type the title instead.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            return;
        }

        var current = _title.Text.Trim();
        if (!userAsked && current.Length > 0 && current != _autoTitle)
            return;

        if (_title.Text != info.Title)
            _year.Text = ""; // another disc: its year is not this one's
        _title.Text = info.Title;
        _autoTitle = info.Title;
        if (info.SeasonHint > 0)
        {
            _series.Checked = true;
            SelectSeason(Math.Min(info.SeasonHint, 99));
        }
        if (info.DiscHint > 0)
            _disc.Value = Math.Min(info.DiscHint, (int)_disc.Maximum);

        var hints = (info.SeasonHint > 0 ? $", season {info.SeasonHint}" : "") + (info.DiscHint > 0 ? $", disc {info.DiscHint}" : "");
        _statusLabel.Text = $"Title from disc label \"{item!.Label}\"{hints} - edit it if it is wrong";
        _ = SuggestTitlesAsync(info.Title);
    }

    /// <summary>Fills the Suggested list from IMDb. A newer search replaces one still running.</summary>
    private async Task SuggestTitlesAsync(string query)
    {
        _searchCancellation?.Cancel();
        var search = _searchCancellation = new CancellationTokenSource();
        ShowSuggestionText($"Searching IMDb for \"{query}\"...");
        IReadOnlyList<TitleCandidate> found;
        try
        {
            found = await new TitleLookup().SearchAsync(query, search.Token);
        }
        catch (Exception ex) when (ex is HttpRequestException or OperationCanceledException)
        {
            if (!IsDisposed && !search.IsCancellationRequested)
                ShowSuggestionText("IMDb could not be reached - type the title and year yourself");
            return;
        }
        if (IsDisposed || search.IsCancellationRequested)
            return;
        if (found.Count == 0)
        {
            ShowSuggestionText($"No matches for \"{query}\" - press Look up... to try other words");
            return;
        }
        _suggested.Items.Clear();
        _suggested.Items.AddRange(found.ToArray<object>());
        _suggested.SelectedIndex = 0;
    }

    private void ShowSuggestionText(string text)
    {
        _suggested.Items.Clear();
        _suggested.Items.Add(text);
        _suggested.SelectedIndex = 0;
        _useSuggestion.Enabled = false;
    }

    private void UseSuggestion()
    {
        if (_suggested.SelectedItem is not TitleCandidate pick || _cancellation != null)
            return;
        _title.Text = FolderName.Clean(pick.Title);
        _year.Text = _lookedUpYear = pick.Year;
        if (pick.IsSeries)
            _series.Checked = true;
        _statusLabel.Text = $"Title set to {pick.Title}{(pick.Year.Length > 0 ? $" ({pick.Year})" : "")}{(pick.IsSeries ? " - TV series ticked, check the season" : "")}";
    }

    private static string DescribeDisk(DriveInfo drive)
    {
        try
        {
            if (!drive.IsReady)
                return $"{SafeNormalize(drive.Name)} (not ready)";
            var label = string.IsNullOrWhiteSpace(drive.VolumeLabel) ? "" : $" {drive.VolumeLabel}";
            return $"{SafeNormalize(drive.Name)}{label} ({drive.AvailableFreeSpace / 1_000_000_000.0:0} GB free)";
        }
        catch (IOException) { return $"{SafeNormalize(drive.Name)}"; }
    }

    private static string? SafeNormalize(string? drive)
    {
        if (string.IsNullOrWhiteSpace(drive))
            return null;
        try { return DriveLetter.Normalize(drive); }
        catch (ArgumentException) { return null; }
    }

    private async Task StartRipAsync()
    {
        if (_drive.SelectedItem is DriveItem { Missing: true } missing)
        {
            MessageBox.Show(this, $"Windows cannot see {missing.Letter}. Check the drive's USB and power leads, or pick another drive.",
                "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            await RefreshOpticalDrivesAsync();
            return;
        }
        if (_drive.SelectedItem is DriveItem { Busy: true } busy)
        {
            MessageBox.Show(this, $"{busy.Letter} is busy - another rip (another tab, MakeMKV, ripaudio or cyanrip) is using it. Pick another drive, or wait until that rip finishes.",
                "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        // Check again: a rip may have started in another window since the list was read
        if (_drive.SelectedItem is DriveItem selectedDrive)
        {
            _start.Enabled = false;
            BusyState now;
            try { now = await GetBusyDrivesAsync(); }
            finally { _start.Enabled = true; }
            if (IsDisposed)
                return;
            if (now.Drives.Contains(selectedDrive.Letter, StringComparer.OrdinalIgnoreCase))
            {
                MessageBox.Show(this, $"{selectedDrive.Letter} is busy - another rip (another tab, MakeMKV, ripaudio or cyanrip) started using it. Pick another drive, or wait until that rip finishes.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
                await RefreshOpticalDrivesAsync();
                return;
            }
            if (now.UnknownMakeMkvRips > 0 &&
                MessageBox.Show(this, $"A MakeMKV rip is running and RipDisc cannot tell which drive it is using. If it is {selectedDrive.Letter}, starting here would disturb it.\n\nRip from {selectedDrive.Letter} anyway?",
                    "RipDisc", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
        }
        // MakeMKV cannot rip a music CD: hand it to ripaudio instead of starting a rip that fails
        if (_drive.SelectedItem is DriveItem { Kind: DiscKind.AudioCd } audio)
        {
            OfferRipAudio(audio);
            return;
        }

        var title = _title.Text.Trim();
        if (title.Length == 0)
        {
            MessageBox.Show(this, "Enter a title first.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            _title.Focus();
            return;
        }
        var year = _year.Text.Trim();
        if (!_series.Checked && year.Length > 0 && !MovieFolder.IsYear(year))
        {
            MessageBox.Show(this, "The year needs four digits, like 2011, or leave it empty.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            _year.Focus();
            return;
        }
        if (!_series.Checked && year.Length == 0 && _config.AskForYear && MovieFolder.YearInTitle(title).Length == 0 && !HasFolderFromEarlierDisc(title))
        {
            if (!LookUpTitle())
                return;
            if (_series.Checked)
            {
                // The pick was a TV series: the season and disc need checking before a rip
                _statusLabel.Text = "TV series ticked - check the season and disc, then press Start rip";
                return;
            }
            title = _title.Text.Trim();
            year = _year.Text.Trim();
        }
        if (!FolderName.IsSafe(title))
        {
            // Offer the cleaned title rather than refusing: "AC/DC: Live" -> "AC DC Live"
            var cleaned = FolderName.Clean(title);
            if (cleaned.Length == 0)
            {
                MessageBox.Show(this, "The title has nothing that can be used as a folder name. Type the title in words.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _title.Focus();
                return;
            }
            var answer = MessageBox.Show(this,
                $"\"{title}\" has characters a folder name cannot hold (\\ / : * ? \" < > |, or a dot or space at the end).{Environment.NewLine}{Environment.NewLine}Use \"{cleaned}\" instead?",
                "RipDisc - clean the title", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            if (answer != DialogResult.Yes)
            {
                _title.Focus();
                return;
            }
            _title.Text = cleaned;
            _year.Text = year; // same title, so its year still holds
            title = cleaned;
        }

        var options = new RipOptions
        {
            Title = title,
            Year = _series.Checked ? "" : year,
            Series = _series.Checked,
            Season = _series.Checked ? (_season.SelectedItem as SeasonChoice)?.Number ?? 0 : 0,
            SpecialsSeason = _series.Checked && (_season.SelectedItem as SeasonChoice)?.Number == 0,
            Disc = (int)_disc.Value,
            Drive = (_drive.SelectedItem as DriveItem)?.Letter ?? string.Empty,
            OutputDrive = (_outputDrive.SelectedItem as DriveItem)?.Letter ?? string.Empty,
            Queue = _queue.Checked,
            Bluray = _bluray.Checked,
            OpenFolderWhenDone = false // done here instead, see ShowFinishedFolders
        };

        OfferOutputDefault(options.OutputDrive);

        // Claimed before the run starts, so a second tab cannot take the same drive or title
        var clash = _claims.TryClaimRip(this, options.Drive, title, TabName);
        if (clash != null)
        {
            MessageBox.Show(this, clash, "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        _queueRun = false;
        _ripIsBluray = options.Bluray;
        _encodeRatio = null;
        ReadEncodeRatio();
        await RunAsync($"Ripping {title}", (ui, token) =>
        {
            var pipeline = new RipPipeline(options, _config, ui) { DiscFinished = FreeDrive };
            var result = pipeline.Run(token);
            return (result, pipeline.FolderToOpen is { } folder ? new[] { folder } : Array.Empty<string>());
        });
    }

    // From the pipeline's thread. The other tabs may use the drive while this one encodes
    private void FreeDrive()
    {
        _claims.ReleaseDrive(this);
        try { BeginInvoke(() => DriveFreed?.Invoke(this, EventArgs.Empty)); }
        catch (InvalidOperationException) { } // the tab is closing
    }

    // Off the UI thread: finding an existing folder reads the output drive. Only the newest answer is shown
    private async Task UpdatePreviewAsync()
    {
        var request = ++_previewRequest;
        var year = _year.Text.Trim();
        var options = new RipOptions
        {
            Title = _title.Text.Trim(),
            Year = _series.Checked || !MovieFolder.IsYear(year) ? "" : year,
            Series = _series.Checked,
            Season = _series.Checked ? (_season.SelectedItem as SeasonChoice)?.Number ?? 0 : 0,
            SpecialsSeason = _series.Checked && (_season.SelectedItem as SeasonChoice)?.Number == 0,
            Disc = (int)_disc.Value,
            OutputDrive = (_outputDrive.SelectedItem as DriveItem)?.Letter ?? string.Empty,
            Queue = _queue.Checked,
            Bluray = _bluray.Checked
        };
        var lines = await Task.Run(() => OutputPreview.Build(options, _config));
        if (IsDisposed || request != _previewRequest)
            return;
        _preview.Text = string.Join(Environment.NewLine, lines);
    }

    private const string JellyfinChoice = "Jellyfin (Film-Feature.mp4, extras folder)";
    private const string PlexChoice = "Plex (Film.mp4, Other folder)";

    private void ChangeLibraryStyle()
    {
        var style = Equals(_libraryStyle.SelectedItem, PlexChoice) ? LibraryNaming.Plex : LibraryNaming.Jellyfin;
        if (style == (_config.PlexStyle ? LibraryNaming.Plex : LibraryNaming.Jellyfin))
            return;
        var saved = _config.SaveLibraryStyle(style);
        _statusLabel.Text = saved
            ? $"Library style {(style == LibraryNaming.Plex ? "Plex" : "Jellyfin")} saved to {RipConfig.FileName} (rip-disc.ps1 uses it too). Files already ripped keep their names."
            : $"Library style {(style == LibraryNaming.Plex ? "Plex" : "Jellyfin")} used in this tab only - {RipConfig.FileName} could not be saved.";
        _previewTimer.Start();
    }

    private void SaveDefaults()
    {
        var disc = (_drive.SelectedItem as DriveItem)?.Letter;
        var output = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        var text = $"New tabs will start with:{Environment.NewLine}{Environment.NewLine}Disc drive: {disc ?? "(none)"}{Environment.NewLine}Output drive: {output ?? "(none)"}{Environment.NewLine}Queue the encode: {(_queue.Checked ? "on" : "off")}{Environment.NewLine}{Environment.NewLine}Save these? rip-disc.ps1 keeps its own defaults.";
        if (MessageBox.Show(this, text, "RipDisc - defaults", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        StoreDefaults(s =>
        {
            s.DiscDrive = disc ?? s.DiscDrive;
            s.OutputDrive = output ?? s.OutputDrive;
            s.QueueEncode = _queue.Checked;
        });
        _config.DefaultInputDrive = disc ?? _config.DefaultInputDrive;
        _config.DefaultOutputDrive = output ?? _config.DefaultOutputDrive;
        UpdateMakeDefaultOutput();
    }

    /// <summary>A rip to a drive that is not the default: offers to make it so, once per drive.</summary>
    private void OfferOutputDefault(string drive)
    {
        if (drive.Length == 0 || !AppSettings.Load(AppSettings.DefaultPath).ShouldOfferOutputDrive(drive, SafeNormalize(_config.DefaultOutputDrive)))
            return;
        var yes = MessageBox.Show(this, $"Make {drive} your default output drive? New tabs then start with it.{Environment.NewLine}{Environment.NewLine}No: it is not asked again for {drive}. \"Save as defaults\" changes it any time.",
            "RipDisc - defaults", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
        StoreDefaults(s => { if (yes) s.OutputDrive = drive; else s.DeclinedOutputDrives.Add(drive); });
        if (yes)
            _config.DefaultOutputDrive = drive;
        UpdateMakeDefaultOutput();
    }

    private void StoreDefaults(Action<AppSettings> change)
    {
        var saved = AppSettings.Update(AppSettings.DefaultPath, change);
        _statusLabel.Text = saved ? "Defaults saved" : "Defaults could not be saved";
        if (!saved)
            AppendLog($"Could not write {AppSettings.DefaultPath}", MessageKind.Warning);
    }

    /// <summary>Asks IMDb for the title and year and fills both boxes. False when cancelled.</summary>
    private bool LookUpTitle()
    {
        using var dialog = new TitleLookupDialog(_title.Text.Trim(), _year.Text.Trim(), new TitleLookup());
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return false;
        _title.Text = dialog.PickedTitle;
        _year.Text = _lookedUpYear = dialog.PickedYear;
        // Only ever ticked here: a film picked while "TV series" is ticked may be a series IMDb lacks
        if (dialog.PickedSeries)
            _series.Checked = true;
        return true;
    }

    /// <summary>Disc 2 of a film goes in Disc 1's folder, whose name settles the year.</summary>
    private bool HasFolderFromEarlierDisc(string title) =>
        _disc.Value > 1 && _outputDrive.SelectedItem is DriveItem output && MovieFolder.FindExisting($@"{output.Letter}\{MovieFolder.Library(_bluray.Checked)}", title) != null;

    private async Task ProcessQueueAsync()
    {
        if (_cancellation != null)
            return;
        var clash = _claims.TryClaimQueue(this, TabName);
        if (clash != null)
        {
            MessageBox.Show(this, clash, "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        _queueRun = true;
        await RunAsync("Processing encode queue", (ui, token) =>
        {
            var processor = new QueueProcessor(_config, ui) { OpenFolderWhenDone = false };
            var result = processor.ProcessAll(token);
            return (result, processor.FoldersToOpen);
        });
    }

    private async Task RunAsync(string description, Func<IRipUI, CancellationToken, (RipResult Result, IReadOnlyList<string> Folders)> work)
    {
        if (_cancellation != null)
            return;

        _lastResult = null;
        _log.Clear();
        ResetProgress();
        SetRunning(true);
        _statusLabel.Text = description + "...";
        _cancellation = new CancellationTokenSource();
        RunningChanged?.Invoke(this, EventArgs.Empty);
        CaptionChanged?.Invoke(this, EventArgs.Empty);
        var ui = new WinFormsRipUI(this);
        var token = _cancellation.Token;

        RipResult result;
        IReadOnlyList<string> folders = Array.Empty<string>();
        try
        {
            (result, folders) = await Task.Run(() => work(ui, token));
        }
        catch (Exception ex)
        {
            AppendLog($"Unexpected error: {ex.Message}", MessageKind.Error);
            result = RipResult.Failed;
        }
        finally
        {
            _cancellation.Dispose();
            _cancellation = null;
            _claims.Release(this);
        }

        _lastResult = result;
        RunningChanged?.Invoke(this, EventArgs.Empty);
        if (IsDisposed)
            return;

        SetRunning(false);
        _progressPanel.Visible = _hasProgress = false;
        _statusLabel.Text = result switch
        {
            RipResult.Success => "Finished",
            RipResult.Cancelled => "Cancelled",
            _ => "Failed - see the log above"
        };
        if (result == RipResult.Failed)
            System.Media.SystemSounds.Exclamation.Play();
        CaptionChanged?.Invoke(this, EventArgs.Empty);

        // After Cancel the tab or window may be closing: leave it alone, the log names the folder
        if (!token.IsCancellationRequested && result != RipResult.Cancelled)
            ShowFinishedFolders(result, folders);
    }

    /// <summary>
    /// Opens the finished files' folder, or asks when the tick box is off. A failed rip opens
    /// its leftovers only when the box is on; it never asks, as the log already says where they are.
    /// </summary>
    private void ShowFinishedFolders(RipResult result, IReadOnlyList<string> folders)
    {
        var existing = folders.Where(Directory.Exists).ToList();
        if (existing.Count == 0)
            return;

        if (!_openWhenDone.Checked)
        {
            if (result != RipResult.Success)
                return;
            RequestAttention();
            var what = _queueRun ? "The encode queue has finished." : $"\"{_title.Text.Trim()}\" has finished.";
            var question = existing.Count == 1 ? "Open the folder now?" : $"Open the {existing.Count} folders now?";
            var answer = MessageBox.Show(this,
                string.Join(Environment.NewLine, new[] { what, "" }.Concat(existing).Concat(new[] { "", question })),
                "RipDisc - finished", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (answer != DialogResult.Yes)
                return;
        }

        foreach (var folder in existing)
            OpenFolder(folder);
    }

    /// <summary>Stops the running rip or queue run (its tab or the window is closing).</summary>
    public void StopRun() => CancelRun();

    private void CancelRun()
    {
        if (_cancellation == null || _cancellation.IsCancellationRequested)
            return;
        _cancellation.Cancel();
        _cancel.Enabled = false;
        _statusLabel.Text = "Cancelling - stopping MakeMKV/HandBrake...";
        AppendLog("Cancel requested.", MessageKind.Warning);
    }

    private void SetRunning(bool running)
    {
        _start.Enabled = !running;
        _processQueue.Enabled = !running;
        _cancel.Enabled = running;
        _year.Enabled = !running && !_series.Checked;
        foreach (Control c in new Control[] { _title, _lookUp, _fromDisc, _series, _disc, _drive, _outputDrive, _queue, _bluray, _suggested })
            c.Enabled = !running;
        _useSuggestion.Enabled = !running && _suggested.SelectedItem is TitleCandidate;
        _season.Enabled = !running && _series.Checked;
    }

    /// <summary>
    /// The tab's caption: the title (or "New rip"), with the progress while a rip runs and a
    /// mark once it has finished (tick, cross, or square for cancelled).
    /// </summary>
    public string Caption
    {
        get
        {
            var title = _queueRun && IsRunning ? "Encode queue" : _title.Text.Trim();
            if (title.Length == 0)
                title = "New rip";
            if (title.Length > 24)
                title = title[..23].TrimEnd() + "\u2026";
            if (IsRunning)
                return (_hasProgress ? $"{_progressBar.Value / 10}% " : "\u25B6 ") + title;
            return _lastResult switch
            {
                RipResult.Success => "\u2713 " + title,
                RipResult.Failed => "\u2717 " + title,
                RipResult.Cancelled => "\u25A0 " + title,
                _ => title
            };
        }
    }

    /// <summary>The current status line, for the window title.</summary>
    public string Status => _statusLabel.Text ?? "";

    internal void RequestAttention() => AttentionNeeded?.Invoke(this, EventArgs.Empty);

    // Reads past logs off the UI thread; until it answers, the defaults are used
    private void ReadEncodeRatio()
    {
        var bluray = _ripIsBluray;
        var logs = _config.LogDirectory;
        _ = Task.Run(() => RipTimeHistory.EncodeToRipRatio(logs, bluray)).ContinueWith(t =>
        {
            if (t.IsCompletedSuccessfully && _ripIsBluray == bluray)
                _encodeRatio = t.Result;
        }, TaskScheduler.Default);
    }

    // "Make default" beside the output drive, or "(default)" when it already is
    private void UpdateMakeDefaultOutput()
    {
        var picked = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        var isDefault = picked != null && string.Equals(picked, SafeNormalize(_config.DefaultOutputDrive), StringComparison.OrdinalIgnoreCase);
        _makeDefaultOutput.Text = isDefault ? "(default)" : "Make default";
        _makeDefaultOutput.LinkArea = isDefault ? new LinkArea(0, 0) : new LinkArea(0, _makeDefaultOutput.Text.Length);
        _makeDefaultOutput.Visible = picked != null;
    }

    private void MakeOutputDriveDefault()
    {
        if ((_outputDrive.SelectedItem as DriveItem)?.Letter is not { } letter)
            return;
        // Kept with the app's other defaults, which win over ripdisc-config.json
        StoreDefaults(s => s.OutputDrive = letter);
        _config.DefaultOutputDrive = letter;
        UpdateMakeDefaultOutput();
    }

    private void ResetProgress()
    {
        _progressTool = null;
        _encodeFile = 1;
        _encodeFiles = 1;
        _progressBar.Value = 0;
        _progressText.Text = "";
        _progressPanel.Visible = _hasProgress = false;
    }

    /// <summary>
    /// Moves the progress bar. MakeMKV: the whole disc, time left estimated from the time so
    /// far. HandBrake: across all files ("file 2 of 5"), with HandBrake's own estimate for
    /// the current file.
    /// </summary>
    internal void ShowToolProgress(ToolProgressUpdate update)
    {
        if (_progressTool != update.Tool)
        {
            _progressTool = update.Tool;
            _progressToolStarted = DateTime.Now;
            if (update.Tool == ProgressTool.HandBrake)
                _encodingStarted = DateTime.Now;
        }

        double overall;
        string text;
        if (update.Tool == ProgressTool.MakeMkv)
        {
            overall = update.Percent;
            var left = ToolProgress.EstimateRemaining(DateTime.Now - _progressToolStarted, update.Percent);
            text = $"Ripping the disc (MakeMKV): {update.Percent:0}%";
            if (left is { } l)
            {
                text += $" - about {ToolProgress.FormatDuration(l)} left of ripping";
                // Whole rip: what is left of ripping, plus encoding at the usual ratio to rip time
                var ripTotal = (DateTime.Now - _progressToolStarted) + l;
                var whole = l + TimeSpan.FromSeconds(ripTotal.TotalSeconds * (_encodeRatio ?? (_ripIsBluray ? RipTimeHistory.DefaultBlurayRatio : RipTimeHistory.DefaultDvdRatio)));
                text += $"  |  whole rip done about {RipTimeHistory.ClockTime(DateTime.Now, whole)} ({ToolProgress.FormatDuration(whole)} left, a guess from past rips)";
            }
        }
        else
        {
            var files = Math.Max(1, _encodeFiles);
            var file = Math.Min(Math.Max(1, _encodeFile), files);
            overall = ((file - 1) + update.Percent / 100.0) / files * 100.0;
            text = (files > 1 ? $"Encoding file {file} of {files} (HandBrake): " : "Encoding (HandBrake): ") + $"{update.Percent:0}%"
                + (update.Eta is { } eta ? $" - about {ToolProgress.FormatDuration(eta)} left for this file" : "");
            if (files > 1 && ToolProgress.EstimateRemaining(DateTime.Now - _encodingStarted, overall) is { } all)
                text += $"  |  all done about {RipTimeHistory.ClockTime(DateTime.Now, all)} ({ToolProgress.FormatDuration(all)} left)";
            else if (files == 1 && update.Eta is { } only)
                text += $"  |  done about {RipTimeHistory.ClockTime(DateTime.Now, only)}";
        }

        var value = (int)Math.Round(Math.Max(0, Math.Min(100, overall)) * 10);
        var captionChanges = value / 10 != _progressBar.Value / 10 || !_hasProgress;
        _progressBar.Value = value;
        _progressText.Text = text;
        _progressPanel.Visible = _hasProgress = true;
        if (captionChanges)
            CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    internal void AppendLog(string message, MessageKind kind)
    {
        if (message.Contains("Blu-ray handling switched on"))
        {
            _ripIsBluray = true;
            _encodeRatio = null;
            ReadEncodeRatio();
        }
        var encodeLine = EncodeFileLine.Match(message);
        if (encodeLine.Success)
        {
            _encodeFile = int.Parse(encodeLine.Groups[1].Value);
            _encodeFiles = int.Parse(encodeLine.Groups[2].Value);
        }

        if (_log.TextLength > MaxLogChars)
        {
            _log.Select(0, _log.TextLength / 2);
            _log.SelectedText = "";
        }

        _log.SelectionStart = _log.TextLength;
        _log.SelectionLength = 0;
        _log.SelectionColor = kind switch
        {
            MessageKind.Header => Color.DeepSkyBlue,
            MessageKind.Success => Color.LimeGreen,
            MessageKind.Error => Color.Tomato,
            MessageKind.Warning => Color.Gold,
            MessageKind.Detail => Color.Gray,
            _ => Color.Gainsboro
        };
        _log.AppendText(message.TrimEnd('\r', '\n') + Environment.NewLine);
        _log.ScrollToCaret();
    }

    internal void SetRipStatus(string status)
    {
        _statusLabel.Text = status;
        CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void OpenFolder(string path)
    {
        if (!Directory.Exists(path))
        {
            MessageBox.Show(this, $"{path} does not exist yet.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        try
        {
            using var _ = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"\"{path}\"") { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            AppendLog($"Could not open {path}: {ex.Message}", MessageKind.Error);
        }
    }

    /// <summary>
    /// Says the drive holds a music CD and offers to start ripaudio's rip-audio.ps1 for it in
    /// its own PowerShell window, like the audio CD guard in rip-disc.ps1. Without a ripaudio
    /// checkout beside this one, shows the command instead.
    /// </summary>
    /// <summary>Raised when the user wants a Music tab for a music CD this tab found.</summary>
    internal event EventHandler<MusicTabRequest>? MusicTabRequested;

    private void OfferRipAudio(DriveItem item)
    {
        var musicDrives = _drive.Items.Cast<DriveItem>().Where(d => d.Kind == DiscKind.AudioCd && !d.Busy).Select(d => d.Letter).ToList();
        var output = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        var others = musicDrives.Where(d => d != item.Letter).ToList();
        var also = others.Count > 0 ? $" There is also a music CD in {string.Join(", ", others)}." : "";

        var closeThis = new TaskDialogButton("Music tab, close this tab") { Tag = 1 };
        var keepThis = new TaskDialogButton("Music tab, keep this tab") { Tag = 2 };
        var page = new TaskDialogPage
        {
            Caption = "RipDisc - music CD",
            Heading = $"{item.Letter} holds a music CD",
            Text = "This tab rips DVDs and Blu-rays. Rip the CD in a Music tab instead? It has the music options " +
                   "(format, cover art, album and artist) and rips with ripaudio, showing its progress there." + also,
            Icon = TaskDialogIcon.Information,
            Buttons = { closeThis, keepThis, TaskDialogButton.Cancel },
            DefaultButton = CanBeClosedForMusic ? closeThis : keepThis
        };
        if (!CanBeClosedForMusic)
            closeThis.Enabled = false;
        var answer = TaskDialog.ShowDialog(this, page);
        if (answer == TaskDialogButton.Cancel || answer.Tag is not int choice)
            return;
        AppendLog($"{item.Letter} holds a music CD - opening a Music tab for it.", MessageKind.Success);
        MusicTabRequested?.Invoke(this, new MusicTabRequest(item.Letter, musicDrives, output, CloseRequestingTab: choice == 1));
    }

    // This tab may close for the Music tab: nothing running, and no title typed (nothing to lose)
    private bool CanBeClosedForMusic => !IsRunning && (_title.Text.Trim().Length == 0 || _title.Text.Trim() == _autoTitle);

    private void SelectSeason(int number) =>
        _season.SelectedItem = _season.Items.Cast<SeasonChoice>().First(c => c.Number == number);

    /// <summary>A Season list entry: its number, or null for no season folder.</summary>
    private sealed record SeasonChoice(int? Number, string Display)
    {
        public override string ToString() => Display;
    }

    private sealed record DriveItem(string Letter, string Display, string? Label, DiscKind Kind = DiscKind.Unknown, bool Busy = false, bool Unsure = false, Task<DriveItem?>? LateRead = null, bool Missing = false)
    {
        public DriveUse Use => this switch
        {
            { Missing: true } => DriveUse.Missing,
            { Busy: true } => DriveUse.Busy,
            { Unsure: true } => DriveUse.NotRead,
            { Kind: DiscKind.AudioCd } => DriveUse.MusicCd,
            { Kind: DiscKind.Dvd or DiscKind.Bluray } => DriveUse.VideoDisc,
            { LateRead: not null } or { Label: not null } => DriveUse.UnknownDisc,
            _ => DriveUse.NoDisc
        };

        public override string ToString() => Display;
    }
}
