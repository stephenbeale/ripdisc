using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// One rip, shown in its own tab of <see cref="MainForm"/>: the same options as RipDisc.exe,
/// a log of everything the pipeline prints, and Cancel wired to the pipeline's
/// CancellationToken. Any number of these run side by side; <see cref="RunClaims"/> stops
/// two of them using the same disc drive, title or encode queue.
/// </summary>
public class RipSessionControl : UserControl, ITabSession
{
    private RipConfig _config;

    private readonly TextBox _title = new() { Width = 320 };
    private readonly TextBox _year = new() { Width = 50, MaxLength = 4 };
    private readonly FlatButton _lookUp = new() { Text = "Look up...", AutoSize = true };
    // Matches from IMDb, filled by itself when a disc's title is read
    private readonly ComboBox _suggested = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 450 };
    private readonly FlatButton _useSuggestion = new() { Text = "Use", AutoSize = true, Enabled = false };
    private readonly FlatButton _pickFolder = new() { Text = "Folder...", AutoSize = true };
    private CancellationTokenSource? _searchCancellation;
    private readonly CheckBox _series = new() { Text = "TV series", AutoSize = true };
    // Season 1 by default; 0 is Jellyfin's extras/specials season; None is a series with no season folders
    private readonly SeasonBox _season = new() { Enabled = false };
    // The next disc of a series, guessed from the ones already there
    private readonly LinkLabel _guessNote = new() { AutoSize = true, Visible = false, UseMnemonic = false, ForeColor = Theme.Muted };
    private DiscGuess? _guess;
    private string? _guessedFor;
    private bool _settingDisc, _discChosen; // set by the app; set by the user, which the app leaves alone
    private int _labelSeason, _labelDisc;
    private readonly NumericUpDown _disc = new() { Minimum = 1, Maximum = 99, Value = 1, Width = 60 };
    private readonly ComboBox _drive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly ComboBox _outputDrive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly LinkLabel _nameDisc = new() { Text = "Name this drive", AutoSize = true, Margin = new Padding(8, 7, 3, 0) };
    private readonly LinkLabel _nameOutput = new() { Text = "Name this drive", AutoSize = true, Margin = new Padding(8, 7, 3, 0) };
    private readonly LinkLabel _makeDefaultOutput = new() { AutoSize = true, Margin = new Padding(8, 7, 3, 0) };
    // Where the big MKV files wait for the encode
    private readonly ComboBox _workRoot = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320, AccessibleName = "Temporary files" };
    private readonly FlatButton _pickWorkRoot = new() { Text = "Folder...", AutoSize = true };
    private readonly LinkLabel _makeDefaultWorkRoot = new() { AutoSize = true, Margin = new Padding(8, 7, 3, 0) };
    private string _defaultWorkRoot = "";
    private bool _stalled;
    private readonly CheckBox _queue = new() { Text = "Rip now, encode later (adds to the queue)", AutoSize = true };
    private readonly CheckBox _bluray = new() { Text = "This is a Blu-ray", AutoSize = true };

    // Read when the rip ends, so it stays enabled and can be changed while one runs
    // Film file naming for this tab's rips; "Make default" saves it to ripdisc-config.json
    private readonly ComboBox _libraryStyle = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 330 };
    private readonly ComboBox _quality = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 330, AccessibleName = "Quality" };
    private readonly LinkLabel _makeDefaultQuality = new() { AutoSize = true, Margin = new Padding(8, 7, 3, 0) };
    private string _defaultQuality = "";
    private EncodeQuality _ripQuality = EncodeQuality.Standard;
    private readonly LinkLabel _makeDefaultStyle = new() { AutoSize = true, Margin = new Padding(8, 7, 3, 0) };
    private readonly CheckBox _openWhenDone = new() { Text = "Open the finished files without asking", AutoSize = true };

    // Series only: name the episodes with rename-series.ps1, after a rip or for a folder ripped before
    private readonly CheckBox _offerNames = new() { Text = "Name the episodes when done", AutoSize = true };
    private readonly FlatButton _renameNow = new() { Text = "Rename episodes..." };
    private readonly FlatButton _start = new() { Text = "Start rip", Primary = true, Font = Theme.Heading, MinimumSize = new Size(0, 40) };
    private readonly FlatButton _cancel = new() { Text = "Cancel", MinimumSize = new Size(84, 40), Enabled = false };
    private readonly FlatButton _processQueue = new() { Text = "Process queue" };
    private readonly FlatButton _saveDefaults = new() { Text = "Save as defaults" };
    private readonly FlatButton _fromDisc = new() { Text = "From disc", AutoSize = true };
    private readonly ToolTip _tips = new();
    // Where the files will go, redrawn as the form changes (OutputPreview)
    private readonly OutputPreviewView _preview = new();
    // The film's or series' poster, when the lookup has one: a check at a glance
    private readonly PictureBox _poster = new() { SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(64, 94), Visible = false, Margin = new Padding(10, 0, 14, 0), Padding = new Padding(1), Anchor = AnchorStyles.Right };
    private static readonly Dictionary<string, Image?> Posters = new(); // by address; small, kept while the app runs
    private TitleCandidate? _pickedTitle;
    private string _posterUrl = "";
    private readonly System.Windows.Forms.Timer _previewTimer = new() { Interval = 300 };
    private int _previewRequest;

    private readonly LogView _log = new() { Dock = DockStyle.Fill, Margin = Padding.Empty };
    private readonly SlimProgress _progressBar = new() { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, 6, 0, 2) };
    private readonly Label _progressText = new() { AutoSize = true, Margin = Padding.Empty, UseMnemonic = false };
    private readonly Card _progressPanel = new() { Dock = DockStyle.Fill, Visible = false };
    // Takes the progress box's place when the rip has ended, until the next one starts
    private readonly FinishedCard _finished = new() { Dock = DockStyle.Fill, Visible = false };
    // Shown while MakeMKV or HandBrakeCLI cannot be found
    private readonly SetupCard _setup = new() { Dock = DockStyle.Fill, Margin = Padding.Empty, Visible = false };
    // Not _progressPanel.Visible: that reads false while another tab is in front
    private bool _hasProgress;

    // Progress state for the current run: when each tool started, and which encode is running
    private ProgressTool? _progressTool;
    private DateTime _progressToolStarted;
    private int _encodeFile = 1;
    // Encode time as a multiple of rip time, from past logs (RipTimeHistory); null until read
    private double? _encodeRatio;
    private bool _ripOnly;   // the encode is queued for later, so ripping is the whole job
    private double _overall; // 0-100, of the rip and the encode together
    private bool _ripIsBluray;
    private DateTime _encodingStarted;
    private int _encodeFiles = 1;
    private static readonly System.Text.RegularExpressions.Regex EncodeFileLine =
        new(@"Encoding file (\d+) of (\d+)", System.Text.RegularExpressions.RegexOptions.Compiled);

    private readonly EjectButton _eject;
    private readonly ToolStripStatusLabel _statusLabel = new() { Text = "Ready", Spring = true, TextAlign = ContentAlignment.MiddleLeft };

    private CancellationTokenSource? _cancellation;
    private readonly RunClaims _claims;
    private RipResult? _lastResult;
    private bool _queueRun;

    /// <summary>Raised when the tab's caption should change (title typed, progress, rip started or finished).</summary>
    public event EventHandler? OtherKindWanted;
    public event EventHandler? CaptionChanged;
    /// <summary>Raised when a rip or queue run starts or ends.</summary>
    public event EventHandler? RunningChanged;
    /// <summary>Raised when this tab's disc is done with, though its encode still runs.</summary>
    public event EventHandler? DriveFreed;
    /// <summary>Raised when the user wants to say where a tool is.</summary>
    public event EventHandler? SettingsRequested;
    /// <summary>Raised before a question is shown, so the window can bring this tab to the front.</summary>
    public event EventHandler? AttentionNeeded;

    /// <summary>How this tab is named in messages from other tabs ("tab 2").</summary>
    public string TabName { get; set; } = "another tab";
    public bool IsRunning => _cancellation != null;
    public double? Progress => IsRunning && _hasProgress ? _overall : null;
    public bool Failed => _lastResult == RipResult.Failed;
    public event EventHandler<string>? LogRequested;
    public Button StartButton => _start;

    // Title text the app filled in from a disc label; a title the user typed is never replaced
    private string? _autoTitle;
    // The disc last read (drive and label), and the one the Suggested list is about
    private string? _filledDisc;
    private string? _suggestedDisc;
    // Year taken from a lookup: dropped when the title is edited afterwards, a typed year is kept
    private string? _lookedUpYear;
    // The title that was looked up, or that the user said is right: Start rip does not ask about it
    private string? _settledTitle;
    // Whether the year goes in the folder's name; shown while there is a year to add
    private readonly CheckBox _addYear = new() { AutoSize = true, Margin = new Padding(0, 3, 0, 3), Visible = false, UseMnemonic = false };
    // The IMDb id of the picked title, and whether it goes in the folder's name
    private string _imdbId = "";
    private bool _settingId;
    private readonly CheckBox _addId = new() { AutoSize = true, Margin = new Padding(0, 3, 0, 3), Visible = false, UseMnemonic = false };
    // Library folder entered -> the one the user said to use, so the next disc does not ask again
    private static readonly Dictionary<string, string> FolderChoices = new(StringComparer.OrdinalIgnoreCase);
    // TV series was ticked by a picked suggestion, so picking a film instead unticks it
    private bool _seriesFromSuggestion;
    private bool _refreshingDrives;
    private bool _refreshAgain;
    private bool _suppressDriveChanged;

    private static readonly TimeSpan DriveReadTimeout = TimeSpan.FromSeconds(3);

    public RipSessionControl(RunClaims claims)
    {
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = Theme.Body;
        BackColor = Theme.Window;
        _claims = claims;
        _config = RipConfig.Load();
        // new object(): this tab's own rip counts as busy too
        _eject = new EjectButton(() => (_drive.SelectedItem as DriveItem)?.Letter, () => DrivesBusy.FindAsync(_claims, new object(), _config.LogDirectory), text => _statusLabel.Text = text);
        // The app's own saved defaults win over the config the scripts share
        var saved = AppSettings.Load(AppSettings.DefaultPath);
        if (SafeNormalize(saved.DiscDrive) is { } discDrive)
            _config.DefaultInputDrive = discDrive;
        if (SafeOutput(saved.OutputDrive) is { } outputDrive)
            _config.DefaultOutputDrive = outputDrive;
        _defaultWorkRoot = SafeWorkRoot(saved.WorkRoot) ?? _config.TempRoot;
        SelectWorkRoot(_defaultWorkRoot);
        _queue.Checked = saved.QueueEncode;
        _quality.Items.AddRange(EncodeQuality.All.ToArray<object>());
        _quality.SelectedItem = EncodeQuality.Of(saved.Quality);
        _defaultQuality = EncodeQuality.Of(saved.Quality).Key;
        _tips.SetToolTip(_quality, "HandBrake's presets: Fast 1080p30, HQ 1080p30 Surround, Super HQ 1080p30 Surround. Better ones keep more detail, take longer and make bigger files. The sizes are typical for a DVD and depend on the disc. A pick is for this tab; \"Make default\" keeps it for new tabs.");
        _quality.SelectedIndexChanged += (_, _) => UpdateMakeDefaultQuality();
        _makeDefaultQuality.LinkClicked += (_, _) =>
        {
            StoreDefaults(s => s.Quality = PickedQuality.Key);
            _defaultQuality = PickedQuality.Key;
            UpdateMakeDefaultQuality();
        };
        UpdateMakeDefaultQuality();
        Dock = DockStyle.Fill;

        var held = LayoutOnce.Build(this, BuildLayout);
        FillDrives();

        _tips.SetToolTip(_season, "0 = extras and specials (Season 0 folder). None, below 0 = no season folder");
        _series.CheckedChanged += (_, _) => { _season.Enabled = _series.Checked; };
        _drive.SelectedIndexChanged += (_, _) => { if (!_suppressDriveChanged) { HideDiscOut(); EndRest(); FillFromDisc(userAsked: false); } };
        _drive.SelectedIndexChanged += (_, _) => NoteDrive();
        VisibleChanged += (_, _) => NoteDrive();
        _fromDisc.Click += (_, _) => { EndRest(); FillFromDisc(userAsked: true); };
        _tips.SetToolTip(_eject, "Open this drive. A drive that is ripping stays shut.");
        _tips.SetToolTip(_fromDisc, "Fill the title (and season/disc for a series) from the disc's label");
        _lookUp.Click += (_, _) => LookUpTitle();
        _tips.SetToolTip(_lookUp, "Find the title and year on IMDb");
        _tips.SetToolTip(_year, "The year, for a \"Title (Year)\" folder. Empty: no year");
        _title.TextChanged += (_, _) =>
        {
            if (_lookedUpYear != null && _year.Text == _lookedUpYear)
                _year.Text = "";
            _lookedUpYear = null;
            SetImdbId("");
        };
        _addYear.Checked = saved.AddYear;
        _tips.SetToolTip(_addYear, "Tells films and series of the same name apart. A series' files are named after its folder, so they get it too");
        _addYear.CheckedChanged += (_, _) =>
        {
            _previewTimer.Start();
            AppSettings.Update(AppSettings.DefaultPath, s => s.AddYear = _addYear.Checked);
        };
        foreach (var box in new[] { _title, _year })
            box.TextChanged += (_, _) => ShowAddYear();
        _tips.SetToolTip(_addId, "Tells the media server exactly which title it is. Only the folder's name gets it, not a series' files");
        _addId.CheckedChanged += (_, _) =>
        {
            _previewTimer.Start();
            if (!_settingId)
                AppSettings.Update(AppSettings.DefaultPath, s => s.AddImdbId = _addId.Checked);
        };
        _libraryStyle.SelectedIndexChanged += (_, _) => ShowImdbId();
        _title.TextChanged += (_, _) => { FormChanged(); EndRest(); };
        _series.CheckedChanged += (_, _) => { FormChanged(); EndRest(); };
        Load += async (_, _) => await RefreshOpticalDrivesAsync();
        _start.Click += async (_, _) => await StartRipAsync();
        _processQueue.Click += async (_, _) => await ProcessQueueAsync();
        _cancel.Click += (_, _) => CancelRun();
        _openWhenDone.Checked = saved.OpenWithoutAsking;
        _offerNames.Checked = saved.OfferEpisodeNames;
        _libraryStyle.Items.AddRange(new object[] { JellyfinChoice, PlexChoice });
        _libraryStyle.SelectedItem = _config.PlexStyle ? PlexChoice : JellyfinChoice;
        _tips.SetToolTip(_libraryStyle, "How a film's files are named. Plex does not recognise \"extras\" or \"-Feature\"; Jellyfin reads Plex's \"Other\" folder too. Series are named the same either way. A pick is for this tab; \"Make default\" keeps it for new tabs.");
        _libraryStyle.SelectedIndexChanged += (_, _) => { UpdateMakeDefaultStyle(); _previewTimer.Start(); };
        _makeDefaultStyle.LinkClicked += (_, _) => MakeStyleDefault();
        UpdateMakeDefaultStyle();
        // Typing waits 0.3 s, so the output drive (maybe asleep) is not asked on every key
        _previewTimer.Tick += async (_, _) => { _previewTimer.Stop(); await GuessDiscAsync(); await UpdatePreviewAsync(); };
        foreach (var box in new Control[] { _title, _year })
            box.TextChanged += (_, _) => { _previewTimer.Stop(); _previewTimer.Start(); };
        _series.CheckedChanged += (_, _) => _previewTimer.Start();
        _season.ValueChanged += (_, _) => _previewTimer.Start();
        _disc.ValueChanged += (_, _) => _previewTimer.Start();
        _season.ValueChanged += (_, _) => DiscChosen();
        _disc.ValueChanged += (_, _) => DiscChosen();
        _guessNote.LinkClicked += (_, _) => UseOtherGuess();
        _outputDrive.SelectedIndexChanged += (_, _) => _previewTimer.Start();
        _queue.CheckedChanged += (_, _) => _previewTimer.Start();
        _bluray.CheckedChanged += (_, _) => _previewTimer.Start();
        Disposed += (_, _) => _previewTimer.Dispose();
        _previewTimer.Start();
        _openWhenDone.CheckedChanged += (_, _) =>
            AppSettings.Update(AppSettings.DefaultPath, s => s.OpenWithoutAsking = _openWhenDone.Checked);
        _offerNames.CheckedChanged += (_, _) =>
            AppSettings.Update(AppSettings.DefaultPath, s => s.OfferEpisodeNames = _offerNames.Checked);
        _tips.SetToolTip(_offerNames, "Shows the new names (Title-S01-E01) for you to check, then renames with rename-series.ps1");
        _renameNow.Click += (_, _) => PickFolderToRename();
        _tips.SetToolTip(_renameNow, "Name the episodes of a series, season or disc folder that is already ripped");
        _saveDefaults.Click += (_, _) => SaveDefaults();
        _tips.SetToolTip(_saveDefaults, "Start new tabs with this disc drive, output drive, file naming and queue choice");
        _tips.SetToolTip(_openWhenDone, "Off: asks Yes or No when a rip or a rename has finished");

        AppendLog(_config.SourcePath != null
            ? $"Config: {_config.SourcePath}"
            : $"No {RipConfig.FileName} found - using defaults (temp folder {_config.TempRoot}).", MessageKind.Detail);
        CheckTools();
        LayoutOnce.Release(held);
        ResumeLayout(false);
        PerformLayout();
    }

    private bool ToolsReady => File.Exists(_config.MakeMkvPath) && File.Exists(_config.HandBrakePath);

    /// <summary>Shows or hides the box that helps install the missing tools.</summary>
    private void CheckTools() => _setup.Show(File.Exists(_config.MakeMkvPath), File.Exists(_config.HandBrakePath));

    // Every few seconds while that box shows: only a program that has turned up changes anything
    private void LookForTools()
    {
        var fresh = RipConfig.Load();
        if (File.Exists(fresh.MakeMkvPath) != File.Exists(_config.MakeMkvPath) || File.Exists(fresh.HandBrakePath) != File.Exists(_config.HandBrakePath))
            ReloadConfig();
    }

    public void ReloadConfig()
    {
        if (IsRunning)
            return;
        var fresh = RipConfig.Load();
        // The drives picked as defaults in this app win over the config file, as at the start
        fresh.DefaultInputDrive = _config.DefaultInputDrive;
        fresh.DefaultOutputDrive = _config.DefaultOutputDrive;
        // Settings changed the temporary folder: tabs that were using it follow
        if (fresh.TempRoot != _config.TempRoot && _defaultWorkRoot == _config.TempRoot)
        {
            var follows = PickedWorkRoot == _defaultWorkRoot;
            _defaultWorkRoot = fresh.TempRoot;
            if (follows)
                SelectWorkRoot(_defaultWorkRoot);
            UpdateMakeDefaultWorkRoot();
        }
        _config = fresh;
        UpdateMakeDefaultStyle();
        CheckTools();
        _previewTimer.Start();
    }

    private void BuildLayout()
    {
        _makeDefaultOutput.Font = Theme.Small;
        _makeDefaultOutput.LinkColor = Theme.Link;
        _makeDefaultQuality.Font = Theme.Small;
        _makeDefaultQuality.LinkColor = Theme.Link;
        _makeDefaultStyle.Font = Theme.Small;
        _makeDefaultStyle.LinkColor = Theme.Link;
        _makeDefaultWorkRoot.Font = Theme.Small;
        _makeDefaultWorkRoot.LinkColor = Theme.Link;
        _workRoot.SelectedIndexChanged += (_, _) => { UpdateMakeDefaultWorkRoot(); _previewTimer.Start(); };
        _pickWorkRoot.Click += (_, _) => PickWorkRoot();
        _makeDefaultWorkRoot.LinkClicked += (_, _) => MakeWorkRootDefault();
        const string workTip = "The disc is copied here first, as large MKV files (about 5-25 GB for a DVD, up to 50 GB or more for a Blu-ray). They are deleted once the MP4 files are made. An internal disk is best.";
        _tips.SetToolTip(_workRoot, workTip);
        _tips.SetToolTip(_pickWorkRoot, workTip);
        UpdateMakeDefaultWorkRoot();
        _suggested.DropDownWidth = 640;
        // A series can have the name and year of a film
        _suggested.Format += (_, e) => { if (e.ListItem is TitleCandidate { IsFeatureFilm: false, Kind.Length: > 0 } c) e.Value = $"{c} - {c.Kind}"; };
        _progressText.Font = Theme.Strong;
        _useSuggestion.Click += (_, _) => UseSuggestion();
        // Only a pick by the user: the list also selects a match by itself when a search ends
        _suggested.SelectionChangeCommitted += (_, _) => UseSuggestion();
        _suggested.SelectedIndexChanged += (_, _) => _useSuggestion.Enabled = _suggested.SelectedItem is TitleCandidate && _cancellation == null;
        _tips.SetToolTip(_useSuggestion, "Put the suggested title and year in the boxes below, where you can change them");
        ShowSuggestionText("(fills in when a disc is read)");
        _outputDrive.SelectedIndexChanged += (_, _) => UpdateMakeDefaultOutput();
        _pickFolder.Click += (_, _) => PickOutputFolder();
        _tips.SetToolTip(_pickFolder, "Save into a folder you choose. The title's own folder is made inside it");
        _makeDefaultOutput.LinkClicked += (_, _) => MakeOutputDriveDefault();

        var disc = _discCard = new Card("Disc", () => _drive.SelectedItem?.ToString() ?? "No drive picked");
        foreach (var link in new[] { _nameDisc, _nameOutput })
        {
            link.Font = Theme.Small;
            link.LinkColor = Theme.Link;
            _tips.SetToolTip(link, "Give the drive your own name, shown in every list");
        }
        _nameDisc.LinkClicked += (_, _) => NameDrive(_drive);
        _nameOutput.LinkClicked += (_, _) => NameDrive(_outputDrive);
        NameDriveDialog.Names.Changed += DriveNamesChanged;
        Disposed += (_, _) => NameDriveDialog.Names.Changed -= DriveNamesChanged;
        disc.Add(new Row((Card.Caption("Disc drive"), false), (_nameDisc, false)));
        var discRow = disc.Add(new Row((_drive, true), (_fromDisc, false), (_eject, false)));
        discRow.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        discRow.Margin = new Padding(0, 0, 0, 4);
        disc.Add(_discOut);
        disc.SizeChanged += (_, _) => _discOut.MaximumSize = new Size(Math.Max(100, disc.ClientSize.Width - LogicalToDeviceUnits(30)), 0);
        _eject.Opened += letter => ShowDiscOut(letter, isOut: true);

        var title = _titleCard = new Card("Title", () => FormSummary.Title(_title.Text, _year.Text, _series.Checked, _season.Season, (int)_disc.Value));
        title.AddField("Suggested", new Row((_suggested, true), (_useSuggestion, false)));
        title.AddField("Name and year", new Row((_title, true), (_year, false), (_lookUp, false)));
        title.Add(_addYear);
        title.Add(_addId);
        title.Add(new Row((_series, false), (Card.Caption("Season"), false), (_season, false), (Card.Caption("Disc"), false), (_disc, false))).Anchor = AnchorStyles.Left | AnchorStyles.Right;
        _guessNote.Font = Theme.Small;
        _guessNote.LinkColor = Theme.Link;
        _guessNote.MaximumSize = new Size(390, 0);
        title.Add(_guessNote);
        var naming = title.Add(new Row((_offerNames, true), (_renameNow, false)));
        naming.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        naming.Visible = _series.Checked;
        _series.CheckedChanged += (_, _) => naming.Visible = _series.Checked;

        var output = _outputCard = new Card("Save to", () => FormSummary.SaveTo((_outputDrive.SelectedItem as DriveItem)?.Called ?? "", LibraryNaming.IsPlex(PickedStyle), PickedQuality, _bluray.Checked, _queue.Checked));
        output.Add(new Row((Card.Caption("Drive or folder"), false), (_makeDefaultOutput, false), (_nameOutput, false)));
        var place = output.Add(new Row((_outputDrive, true), (_pickFolder, false)));
        place.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        place.Margin = new Padding(0, 0, 0, 4);
        output.Add(new Row((Card.Caption("Temporary files (large, deleted when done)"), false), (_makeDefaultWorkRoot, false)));
        var work = output.Add(new Row((_workRoot, true), (_pickWorkRoot, false)));
        work.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        work.Margin = new Padding(0, 0, 0, 4);
        output.Add(new Row((Card.Caption("File names for"), false), (_makeDefaultStyle, false)));
        var style = output.Add(_libraryStyle);
        style.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        style.Margin = new Padding(0, 0, 0, 4);
        output.Add(new Row((Card.Caption("Quality"), false), (_makeDefaultQuality, false)));
        output.Add(_quality).Anchor = AnchorStyles.Left | AnchorStyles.Right;
        _quality.Margin = new Padding(0, 0, 0, 4);
        foreach (var box in new[] { _bluray, _queue, _openWhenDone })
        {
            box.Margin = new Padding(0, 5, 0, 0);
            output.Add(box);
        }

        var form = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, BackColor = Theme.Window };
        LayoutOnce.HoldBack(form);
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        var cards = new Dictionary<string, Card> { ["Disc"] = disc, ["Title"] = title, ["Save to"] = output };
        var closed = AppSettings.Load(AppSettings.DefaultPath).ClosedCards ?? new();
        foreach (var (name, card) in cards)
        {
            card.Dock = DockStyle.Fill;
            form.Controls.Add(card);
            card.Open = !closed.Contains(name);
            // New tabs, and the next start, open the same way
            card.Toggled += (_, _) => AppSettings.Update(AppSettings.DefaultPath, s =>
                s.ClosedCards = (s.ClosedCards ?? new()).Where(n => n != name).Concat(card.Open ? Array.Empty<string>() : new[] { name }).ToList());
        }
        void Refresh(object? sender, EventArgs e)
        {
            foreach (var card in cards.Values)
                card.RefreshSummary();
        }
        foreach (var box in new[] { _title, _year })
            box.TextChanged += Refresh;
        foreach (var list in new[] { _drive, _outputDrive, _libraryStyle, _quality })
            list.SelectedIndexChanged += Refresh;
        foreach (var tick in new[] { _series, _bluray, _queue })
            tick.CheckedChanged += Refresh;
        _season.ValueChanged += Refresh;
        _disc.ValueChanged += Refresh;
        _previewTimer.Tick += Refresh; // a new name for a drive
        // A short window scrolls the form; the buttons below it stay in view
        var scroll = new ScrollArea(form);

        var actions = new Row((_start, true), (_cancel, false)) { Dock = DockStyle.Fill };
        var more = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Dock = DockStyle.Fill, Margin = new Padding(0, 4, 0, 0) };
        foreach (var button in new[] { _processQueue, _saveDefaults })
        {
            button.Font = Theme.Small;
            button.Margin = new Padding(0, 0, 6, 0);
            more.Controls.Add(button);
        }

        var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Margin = new Padding(0, 0, 12, 0), BackColor = Theme.Window };
        LayoutOnce.HoldBack(left);
        left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var kinds = new KindSwitch(music: false);
        kinds.OtherWanted += (_, _) => OtherKindWanted?.Invoke(this, EventArgs.Empty);
        left.Controls.Add(kinds);
        left.Controls.Add(scroll);
        left.Controls.Add(actions);
        left.Controls.Add(more);

        _setup.SettingsRequested += (_, _) => SettingsRequested?.Invoke(this, EventArgs.Empty);
        _setup.LookAgain += (_, _) => LookForTools();

        var preview = new Card("Where the files go") { Dock = DockStyle.Fill };
        preview.Add(_preview).Anchor = AnchorStyles.Left | AnchorStyles.Right;
        // At the right, beside the heading too, so the box hardly grows; half-way up it
        preview.ColumnCount = 2;
        preview.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        preview.Controls.Add(_poster, 1, 0);
        preview.SetRowSpan(_poster, 2);
        _poster.Paint += (_, e) => ControlPaint.DrawBorder(e.Graphics, _poster.ClientRectangle, Theme.Muted, ButtonBorderStyle.Solid);
        Disposed += (_, _) => _poster.Image = null; // shared with other tabs
        _progressPanel.Add(_discOutBeside);
        _progressPanel.Add(_progressText);
        _progressPanel.Add(_progressBar);

        var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Margin = Padding.Empty, BackColor = Theme.Window };
        LayoutOnce.HoldBack(right);
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (var i = 0; i < 4; i++)
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        right.Controls.Add(_setup, 0, 0);
        right.Controls.Add(preview, 0, 1);
        right.Controls.Add(_progressPanel, 0, 2);
        right.Controls.Add(_finished, 0, 3);
        right.Controls.Add(_log, 0, 4);
        _finished.NameFolder += folder => _ = NameAsync(folder, asked: true);
        _finished.OpenFolders += OpenFolder;
        _finished.ShowLog += log => LogRequested?.Invoke(this, log);
        // Long lines wrap inside their box instead of being cut off
        right.SizeChanged += (_, _) =>
        {
            var width = Math.Max(100, right.ClientSize.Width - LogicalToDeviceUnits(32));
            _progressText.MaximumSize = _discOutBeside.MaximumSize = new Size(width, 0);
            _setup.FitTo(width);
            _finished.FitTo(width);
        };

        var body = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Padding = new Padding(12, 12, 12, 6), BackColor = Theme.Window };
        LayoutOnce.HoldBack(body);
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 440));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        body.Controls.Add(left, 0, 0);
        body.Controls.Add(right, 1, 0);

        var status = new StatusStrip { BackColor = Theme.Window, SizingGrip = false, RenderMode = ToolStripRenderMode.System };
        _statusLabel.ForeColor = Theme.Muted;
        status.Items.Add(_statusLabel);
        Controls.Add(body);
        Controls.Add(status);
    }

    private void FillDrives()
    {
        var defaultInput = SafeNormalize(_config.DefaultInputDrive);
        var defaultOutput = SafeOutput(_config.DefaultOutputDrive);

        foreach (var drive in DriveInfo.GetDrives())
        {
            var letter = SafeNormalize(drive.Name);
            if (letter == null)
                continue;

            if (drive.DriveType is DriveType.Fixed or DriveType.Removable or DriveType.Network)
                _outputDrive.Items.Add(DescribeDisk(letter, drive));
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
                match = OutputLocation.IsFolder(letter) ? new DriveItem(letter, DescribeFolder(letter), null)
                    : new DriveItem(letter, " - not connected", null, Missing: true);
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
                var busy = await DrivesBusy.FindAsync(_claims, this, _config.LogDirectory);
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
                    // A running tab keeps showing the drive it is ripping, a finished one the drive it used
                    if (!IsRunning && !_resting)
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

    private static async Task<DriveItem?> ReadOpticalAsync(DriveInfo drive, DrivesBusy busy)
    {
        var letter = SafeNormalize(drive.Name);
        if (letter == null)
            return null;
        if (busy.Drives.Contains(letter, StringComparer.OrdinalIgnoreCase))
            return new DriveItem(letter, " - busy, another rip is using it", null, DiscKind.Unknown, Busy: true);
        // A MakeMKV rip whose drive is not known could be reading this one: do not read it
        if (busy.UnknownMakeMkvRips > 0)
            return new DriveItem(letter, " - not read, a MakeMKV rip is running", null, DiscKind.Unknown, Unsure: true);

        Task<DriveItem?> read = Task.Run<DriveItem?>(() =>
        {
            try
            {
                if (!drive.IsReady)
                    return new DriveItem(letter, " - no disc", null);
                var kind = DiscType.Detect(drive.RootDirectory.FullName, drive.VolumeLabel);
                var what = kind switch
                {
                    DiscKind.AudioCd => " - music CD (Music tab)",
                    DiscKind.Bluray => " - Blu-ray",
                    DiscKind.Dvd => " - DVD",
                    _ => ""
                };
                return new DriveItem(letter, $" [{drive.VolumeLabel}]{what}", drive.VolumeLabel, kind);
            }
            catch (IOException) { return new DriveItem(letter, "", null); }
            catch (UnauthorizedAccessException) { return new DriveItem(letter, "", null); }
        });
        var finished = await Task.WhenAny(read, Task.Delay(DriveReadTimeout));
        return finished == read ? read.Result : new DriveItem(letter, " - still reading the disc...", null, LateRead: read);
    }

    /// <summary>
    /// Puts the selected disc's cleaned label in the title box, and its season/disc numbers
    /// in the series fields. Automatic fills (drive picked, disc inserted) never replace a
    /// title the user typed; the From disc button always does.
    /// </summary>
    private void FillFromDisc(bool userAsked)
    {
        if (_cancellation != null || (_resting && !userAsked))
            return;

        var item = _drive.SelectedItem as DriveItem;
        var info = item is { Busy: false, Unsure: false, LateRead: null } and not { Kind: DiscKind.AudioCd } ? DiscLabel.Clean(item.Label) : null;
        // Suggestions belong to the disc in the drive, never to the one before it
        if (info == null)
            ClearSuggestions();
        if (item?.Busy == true)
        {
            _statusLabel.Text = $"{item.Called} is busy - another rip is using it. Pick another drive.";
            if (userAsked)
                MessageBox.Show(this, $"{item.Called} is busy - another rip (another tab, MakeMKV, ripaudio or cyanrip) is using it, so RipDisc does not read it. Pick another drive, or wait until that rip finishes.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (item?.Unsure == true)
        {
            _statusLabel.Text = $"{item.Called} not read - a MakeMKV rip is running and its drive is not known.";
            if (userAsked)
                MessageBox.Show(this, $"A MakeMKV rip is running and RipDisc cannot tell which drive it is using, so {item.Called} is not read in case it is that one. Type the title yourself, or wait until that rip finishes.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (item?.LateRead != null)
        {
            _statusLabel.Text = $"{item.Called} is still reading its disc - the title fills in when it answers.";
            if (userAsked)
                MessageBox.Show(this, $"{item.Called} is still reading its disc. The title fills in by itself when the drive answers. If it never does, eject the disc and put it back in, or type the title.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (item?.Kind == DiscKind.AudioCd)
        {
            _statusLabel.Text = $"{item.Called} holds a music CD - press From disc to rip it in a Music tab";
            if (userAsked)
                OfferRipAudio(item);
            return;
        }
        // The disc itself says which it is; a wrong tick burns every subtitle into the picture
        if (item?.Kind is DiscKind.Bluray or DiscKind.Dvd)
            _bluray.Checked = item.Kind == DiscKind.Bluray;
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

        var disc = DiscKey(item)!;
        if (userAsked || disc != _suggestedDisc)
        {
            _suggestedDisc = disc;
            _ = SuggestTitlesAsync(info.Title);
        }
        var current = _title.Text.Trim();
        var sameDisc = disc == _filledDisc;
        _filledDisc = disc;
        if (!sameDisc || userAsked)
        {
            _labelSeason = info.SeasonHint;
            _labelDisc = info.DiscHint;
            _guessedFor = null;
            _discChosen = false;
        }
        // The drives are read again now and then: the same disc must not undo a pick or an edit
        if (!userAsked && current.Length > 0 && (sameDisc || current != _autoTitle))
            return;

        if (_title.Text != info.Title)
            _year.Text = ""; // another disc: its year is not this one's
        _title.Text = info.Title;
        _autoTitle = info.Title;
        if (info.SeasonHint > 0)
        {
            _series.Checked = true;
        }
        if (info.SeasonHint > 0 || info.DiscHint > 0)
            SetDisc(info.SeasonHint > 0 ? Math.Min(info.SeasonHint, 99) : _season.Season, info.DiscHint > 0 ? info.DiscHint : (int)_disc.Value);

        var hints = (info.SeasonHint > 0 ? $", season {info.SeasonHint}" : "") + (info.DiscHint > 0 ? $", disc {info.DiscHint}" : "");
        _statusLabel.Text = $"Title from disc label \"{item!.Label}\"{hints} - edit it if it is wrong";
    }

    private static string? DiscKey(DriveItem? item) => item?.Label == null ? null : $"{item.Letter} {item.Label}";

    /// <summary>A title picked for the disc in the drive counts as filled in, so the next disc replaces it.</summary>
    private void TitlePicked()
    {
        if (_filledDisc != null && DiscKey(_drive.SelectedItem as DriveItem) == _filledDisc)
            _autoTitle = _title.Text.Trim();
    }

    private void ClearSuggestions()
    {
        _searchCancellation?.Cancel();
        _suggestedDisc = null;
        ShowSuggestionText("(fills in when a disc is read)");
    }

    /// <summary>Fills the Suggested list: the cleaned disc title, then IMDb's matches. A newer search replaces one still running.</summary>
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
        _suggested.Items.AddRange(TitleLookup.Choices(query, found).ToArray<object>());
        // Only a film of the same name is picked for the user; otherwise the title as it is
        _suggested.SelectedIndex = TitleLookup.Sure(found, query) != null ? 1 : 0;
        await ShowPosterAsync();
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
        _pickedTitle = pick;
        _lookedUpTitle = FolderName.Clean(pick.Title);
        _title.Text = _lookedUpTitle;
        _year.Text = _lookedUpYear = pick.Year;
        SetImdbId(pick.ImdbId, add: true); // the row says it has the id
        _settledTitle = _title.Text.Trim();
        TitlePicked();
        if (pick.IsSeries && !_series.Checked)
            _series.Checked = _seriesFromSuggestion = true;
        else if (!pick.IsSeries && _seriesFromSuggestion)
            _series.Checked = _seriesFromSuggestion = false;
        FormChanged(); // also when the title was the same already
        _statusLabel.Text = $"Title set to {pick.Title}{(pick.Year.Length > 0 ? $" ({pick.Year})" : "")}{(pick.IsSeries ? " - TV series ticked, check the season" : "")}";
    }

    /// <param name="add">Tick the box; otherwise it is as the user last left it.</param>
    private void SetImdbId(string id, bool add = false)
    {
        _imdbId = id;
        _settingId = true;
        _addId.Checked = id.Length > 0 && (add || AppSettings.Load(AppSettings.DefaultPath).AddImdbId);
        _settingId = false;
        ShowImdbId();
        _previewTimer.Start();
    }

    private void ShowImdbId()
    {
        _addId.Text = $"Add {MovieFolder.IdTag(_imdbId, LibraryNaming.IsPlex(PickedStyle))} to the folder's name";
        _addId.Visible = _imdbId.Length > 0;
    }

    // A title that has its year in it already ("Musica Surfica (2008)") has nothing to add
    private bool HasYearToAdd => MovieFolder.IsYear(_year.Text.Trim()) && MovieFolder.YearInTitle(_title.Text).Length == 0;

    /// <summary>There is a year, and the user does not want it in the folder's name.</summary>
    private bool LeaveYearOut => HasYearToAdd && !_addYear.Checked;

    private void ShowAddYear()
    {
        _addYear.Text = $"Add ({_year.Text.Trim()}) to the folder's name";
        _addYear.Visible = HasYearToAdd;
    }

    private string LibraryParent => OutputLocation.LibraryFolder((_outputDrive.SelectedItem as DriveItem)?.Letter ?? _config.DefaultOutputDrive, _series.Checked, _bluray.Checked);

    /// <summary>The title's folder as entered, and the one it is in already under another name. Reads the output drive, not on the window's thread.</summary>
    private async Task<(string Folder, string? Other)> FindFolderAsync(string title, string year)
    {
        var (id, series, plex, addYear) = (_addId.Checked ? _imdbId : "", _series.Checked, LibraryNaming.IsPlex(PickedStyle), !LeaveYearOut);
        // A film with no id is worked out by RipPaths, unless its year is to be left out
        if (title.Length == 0 || !FolderName.IsSafe(title) || (!series && id.Length == 0 && addYear) || _outputDrive.SelectedItem is not DriveItem)
            return ("", null);
        var parent = LibraryParent;
        var found = await Task.Run(() => MovieFolder.Choose(parent, title, year, id, plex, series, addYear));
        return found.Other != null && FolderChoices.TryGetValue(Path.Combine(parent, found.Folder), out var chosen) ? (chosen, null) : found;
    }

    /// <summary>The folder to rip into, asking when the title is there already under another name. Null: cancelled.</summary>
    private async Task<string?> PickTitleFolderAsync(string title, string year)
    {
        var (folder, other) = await FindFolderAsync(title, year);
        if (other == null || IsDisposed)
            return folder;
        var parent = LibraryParent;
        var (oldPath, newPath) = (Path.Combine(parent, other), Path.Combine(parent, folder));
        switch (TaskDialog.ShowDialog(this, FolderQuestion(other, folder, _series.Checked)).Tag)
        {
            case "keep":
                return FolderChoices[newPath] = other;
            case "new":
                return FolderChoices[newPath] = folder;
            case "rename":
                var problem = WhyNotRename(oldPath, title);
                if (problem == null)
                    try { await Task.Run(() => Directory.Move(oldPath, newPath)); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { problem = ex.Message; }
                if (IsDisposed)
                    return null;
                if (problem == null)
                {
                    AppendLog($"Renamed the folder {oldPath} to {folder}", MessageKind.Success);
                    return folder;
                }
                MessageBox.Show(this, $"The folder keeps its name: {problem}\n\nPress Start rip again to choose something else.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return null;
            default:
                return null;
        }
    }

    private string? WhyNotRename(string path, string title)
    {
        if (_claims.IsSavingInto(path))
            return "another rip is saving into it.";
        if (RenameWindow.AnyIn(path))
            return "a \"Name the episodes?\" window is open for it.";
        try
        {
            return new RipQueue(_config.QueueFilePath).Read().Any(j => j.Title.Equals(title, StringComparison.OrdinalIgnoreCase))
                ? "a disc of it is waiting in the encode queue." : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Text.Json.JsonException) { return "the encode queue could not be read."; }
    }

    private static TaskDialogPage FolderQuestion(string there, string entered, bool series)
    {
        var keep = new TaskDialogCommandLinkButton($"Keep using \"{there}\"", "This disc goes in with what is there") { Tag = "keep" };
        return new TaskDialogPage
        {
            Caption = "RipDisc",
            Heading = "It is there already, under another name",
            Text = $"In your library: {there}\nYou entered: {entered}",
            AllowCancel = true,
            Buttons =
            {
                new TaskDialogCommandLinkButton($"Rename the folder to \"{entered}\"", "Everything in it stays; its files keep their names") { Tag = "rename" },
                keep,
                new TaskDialogCommandLinkButton("Make a second folder", $"The {(series ? "series" : "film")} will be in two places") { Tag = "new" },
                TaskDialogButton.Cancel
            },
            DefaultButton = keep
        };
    }

    private void PickOutputFolder()
    {
        var current = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        using var dialog = new FolderBrowserDialog
        {
            Description = "Choose the folder to save rips in",
            UseDescriptionForTitle = true,
            InitialDirectory = current == null ? "" : current + "\\"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;
        if (dialog.SelectedPath.StartsWith(@"\\", StringComparison.Ordinal))
        {
            MessageBox.Show(this, "RipDisc needs a folder on a drive with a letter. Give the network folder a drive letter in Windows first (Map network drive).",
                "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (SafeOutput(dialog.SelectedPath) is { } location)
            SelectOrAdd(_outputDrive, location);
    }

    private sealed record WorkRootItem(string Folder)
    {
        public override string ToString() => Folder + DescribeFolder(Folder);
    }

    private string PickedWorkRoot => (_workRoot.SelectedItem as WorkRootItem)?.Folder ?? _config.TempRoot;

    private static string? SafeWorkRoot(string? folder)
    {
        if (string.IsNullOrWhiteSpace(folder) || !Path.IsPathFullyQualified(folder))
            return null;
        try { return Path.GetFullPath(folder); }
        catch (Exception ex) when (ex is ArgumentException or IOException or NotSupportedException) { return null; }
    }

    private void SelectWorkRoot(string folder)
    {
        var item = _workRoot.Items.Cast<WorkRootItem>().FirstOrDefault(i => i.Folder.Equals(folder, StringComparison.OrdinalIgnoreCase));
        if (item == null)
            _workRoot.Items.Add(item = new WorkRootItem(folder));
        _workRoot.SelectedItem = item;
    }

    private void PickWorkRoot()
    {
        using var dialog = new FolderBrowserDialog
        {
            Description = "Choose the folder for temporary files",
            UseDescriptionForTitle = true,
            InitialDirectory = PickedWorkRoot
        };
        if (dialog.ShowDialog(this) == DialogResult.OK && SafeWorkRoot(dialog.SelectedPath) is { } folder)
            SelectWorkRoot(folder);
    }

    private void UpdateMakeDefaultWorkRoot() =>
        ShowDefaultLink(_makeDefaultWorkRoot, PickedWorkRoot.Equals(_defaultWorkRoot, StringComparison.OrdinalIgnoreCase));

    private void MakeWorkRootDefault()
    {
        var folder = PickedWorkRoot;
        // Back to the config's own folder: follow it again if it changes
        StoreDefaults(s => s.WorkRoot = folder == _config.TempRoot ? null : folder);
        _defaultWorkRoot = folder;
        UpdateMakeDefaultWorkRoot();
    }

    private static string DescribeFolder(string folder)
    {
        try { return $" ({new DriveInfo(folder[..2]).AvailableFreeSpace / 1_000_000_000.0:0} GB free)"; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return " (not connected)"; }
    }

    private static string? SafeOutput(string? location)
    {
        if (string.IsNullOrWhiteSpace(location))
            return null;
        try { return OutputLocation.Normalize(location); }
        catch (Exception ex) when (ex is ArgumentException or IOException or NotSupportedException) { return null; }
    }

    private static DriveItem DescribeDisk(string letter, DriveInfo drive)
    {
        try
        {
            return drive.IsReady
                ? new DriveItem(letter, $" - {drive.AvailableFreeSpace / 1_000_000_000.0:0} GB free", null, DiskLabel: drive.VolumeLabel)
                : new DriveItem(letter, " - not ready", null);
        }
        catch (IOException) { return new DriveItem(letter, "", null); }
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
        if (_drive.SelectedItem == null)
        {
            FocusIn(_drive);
            MessageBox.Show(this, "Pick the drive the disc is in first.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (_drive.SelectedItem is DriveItem { Missing: true } missing)
        {
            FocusIn(_drive);
            MessageBox.Show(this, $"Windows cannot see {missing.Called}. Check the drive's USB and power leads, or pick another drive.",
                "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            await RefreshOpticalDrivesAsync();
            return;
        }
        if (_drive.SelectedItem is DriveItem { Busy: true } busy)
        {
            // The list may be old: look again before saying no
            var titleBefore = _title.Text;
            _start.Enabled = false;
            try { await RefreshOpticalDrivesAsync(); }
            finally { _start.Enabled = !IsRunning; }
            if (IsDisposed || IsRunning)
                return;
            if (_drive.Items.Cast<DriveItem>().Any(d => d.Letter == busy.Letter && !d.Busy))
            {
                // Never start with a title the user has not seen
                if (_title.Text != titleBefore || (_drive.SelectedItem as DriveItem)?.Letter != busy.Letter)
                {
                    _statusLabel.Text = $"{busy.Called} is free now - check the title, then press Start rip again.";
                    return;
                }
            }
            else
            {
                FocusIn(_drive);
                MessageBox.Show(this, $"{busy.Called} is busy - another rip (another tab, MakeMKV, ripaudio or cyanrip) is using it. Pick another drive, or wait until that rip finishes.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }
        // Check again: a rip may have started in another window since the list was read
        if (_drive.SelectedItem is DriveItem selectedDrive)
        {
            _start.Enabled = false;
            DrivesBusy now;
            try { now = await DrivesBusy.FindAsync(_claims, this, _config.LogDirectory); }
            finally { _start.Enabled = true; }
            if (IsDisposed)
                return;
            if (now.Drives.Contains(selectedDrive.Letter, StringComparer.OrdinalIgnoreCase))
            {
                FocusIn(_drive);
                MessageBox.Show(this, $"{selectedDrive.Called} is busy - another rip (another tab, MakeMKV, ripaudio or cyanrip) started using it. Pick another drive, or wait until that rip finishes.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
                await RefreshOpticalDrivesAsync();
                return;
            }
            if (now.UnknownMakeMkvRips > 0 &&
                MessageBox.Show(this, $"A MakeMKV rip is running and RipDisc cannot tell which drive it is using. If it is {selectedDrive.Called}, starting here would disturb it.\n\nRip from {selectedDrive.Called} anyway?",
                    "RipDisc", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
        }
        // MakeMKV cannot rip a music CD: hand it to ripaudio instead of starting a rip that fails
        if (_drive.SelectedItem is DriveItem { Kind: DiscKind.AudioCd } audio)
        {
            OfferRipAudio(audio);
            return;
        }

        if (!ToolsReady)
        {
            CheckTools();
            SettingsRequested?.Invoke(this, EventArgs.Empty);
            return;
        }

        // Looked at again: it may have been plugged in since the list was made
        if (_outputDrive.SelectedItem is not DriveItem target || (target.Missing && !await Task.Run(() => Directory.Exists(target.Letter + "\\"))))
        {
            FocusIn(_outputDrive);
            MessageBox.Show(this, _outputDrive.SelectedItem is DriveItem gone
                    ? $"Windows cannot see {gone.Called}, where the files should go. Plug it in, or pick another drive or folder." : "Pick where the files should go first.",
                "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var title = _title.Text.Trim();
        if (title.Length == 0)
        {
            FocusIn(_title);
            MessageBox.Show(this, "Enter a title first.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var year = _year.Text.Trim();
        if (year.Length > 0 && !MovieFolder.IsYear(year))
        {
            FocusIn(_year);
            MessageBox.Show(this, "The year needs four digits, like 2011, or leave it empty.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (!_series.Checked && year.Length == 0 && _config.AskForYear && MovieFolder.YearInTitle(title).Length == 0 && !HasFolderFromEarlierDisc(title))
        {
            if (!LookUpTitle())
                return;
            if (_series.Checked)
            {
                // The pick was a TV series: the season and disc need checking before a rip
                FocusIn(_season);
                _statusLabel.Text = "TV series ticked - check the season and disc, then press Start rip";
                return;
            }
            title = _title.Text.Trim();
            year = _year.Text.Trim();
        }
        else if (await ShouldOfferLookupAsync(title, year))
        {
            if (IsDisposed || IsRunning)
                return;
            var choice = TaskDialog.ShowDialog(this, LookupQuestion(title, _series.Checked));
            if (choice.Tag is not bool lookUp)
                return;
            if (lookUp)
            {
                var wasSeries = _series.Checked;
                if (!LookUpTitle())
                    return;
                // Another name, or a film that is a series after all: its season and disc were not seen yet
                if (_series.Checked && (!wasSeries || !_title.Text.Trim().Equals(title, StringComparison.OrdinalIgnoreCase)))
                {
                    FocusIn(_season);
                    _statusLabel.Text = "Title set - check the season and disc, then press Start rip";
                    return;
                }
                title = _title.Text.Trim();
                year = _year.Text.Trim();
            }
        }
        if (!FolderName.IsSafe(title))
        {
            // Offer the cleaned title rather than refusing: "AC/DC: Live" -> "AC DC Live"
            var cleaned = FolderName.Clean(title);
            if (cleaned.Length == 0)
            {
                MessageBox.Show(this, "The title has nothing that can be used as a folder name. Type the title in words.",
                    "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                FocusIn(_title);
                return;
            }
            var answer = MessageBox.Show(this,
                $"\"{title}\" has characters a folder name cannot hold (\\ / : * ? \" < > |, or a dot or space at the end).{Environment.NewLine}{Environment.NewLine}Use \"{cleaned}\" instead?",
                "RipDisc - clean the title", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            if (answer != DialogResult.Yes)
            {
                FocusIn(_title);
                return;
            }
            _title.Text = cleaned;
            _year.Text = year; // same title, so its year still holds
            title = cleaned;
        }

        _settledTitle = title;
        _start.Enabled = false;
        string? titleFolder;
        try { titleFolder = await PickTitleFolderAsync(title, year); }
        finally { _start.Enabled = !IsRunning; }
        if (titleFolder == null || IsDisposed || IsRunning)
            return;
        var options = new RipOptions
        {
            Title = title,
            Year = year,
            Folder = titleFolder,
            Series = _series.Checked,
            Season = _series.Checked ? _season.Season ?? 0 : 0,
            SpecialsSeason = _series.Checked && _season.Season == 0,
            Disc = (int)_disc.Value,
            Drive = (_drive.SelectedItem as DriveItem)?.Letter ?? string.Empty,
            OutputDrive = (_outputDrive.SelectedItem as DriveItem)?.Letter ?? string.Empty,
            WorkRoot = PickedWorkRoot,
            Queue = _queue.Checked,
            Bluray = _bluray.Checked,
            LibraryStyle = PickedStyle,
            Quality = PickedQuality.Key,
            OpenFolderWhenDone = false // done here instead, see ShowFinishedFolders
        };

        if (RipPaths.WorkFolderProblem(RipPaths.WorkFolder(options, _config), RipPaths.Create(options, _config).FinalOutputDir) is { } problem)
        {
            MessageBox.Show(this, problem, "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        OfferOutputDefault(options.OutputDrive);

        // Claimed before the run starts, so a second tab cannot take the same drive or the same disc of a title
        var clash = _claims.TryClaimRip(this, options.Drive, DescribeRip(options), TabName, RipPaths.WorkFolder(options, _config),
            options.Series ? RipPaths.Create(options, _config).FinalOutputDir : null);
        if (clash != null)
        {
            MessageBox.Show(this, clash, "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        _queueRun = false;
        _ripOnly = options.Queue;
        _ripQuality = PickedQuality;
        _lookedUpTitle = null; // looked up for this rip; the next disc needs its own
        _picked = null;
        _rip = RipName.Of(options.Title, options.Series, options.HasSeasonFolder ? options.Season : null, options.Disc);
        _ripDrive = options.Drive;
        _ripIsBluray = options.Bluray;
        _encodeRatio = null;
        ReadEncodeRatio();
        await RunAsync($"Ripping {title}", (ui, token) =>
        {
            var pipeline = new RipPipeline(options, _config, ui)
            {
                DiscFinished = isOut => FreeDrive(options.Drive, isOut),
                FolderInUse = folder => _claims.IsFinalFolderInUse(this, folder),
                FinalFolderChanged = folder => _claims.ChangeFinalFolder(this, folder)
            };
            _logLocation = pipeline.LogFilePath;
            var result = pipeline.Run(token);
            return (result, pipeline.FolderToOpen is { } folder ? new[] { folder } : Array.Empty<string>(), pipeline.Summary);
        });
    }

    private static string DescribeRip(RipOptions options) =>
        $"\"{options.Title}\"{(options.HasSeasonFolder ? $" Season {options.Season}" : "")} Disc {options.Disc}";

    // From the pipeline's thread. The other tabs may use the drive while this one encodes
    private void FreeDrive(string drive, bool isOut)
    {
        _claims.ReleaseDrive(this);
        try
        {
            BeginInvoke(() =>
            {
                ShowDiscOut(drive, isOut);
                DriveFreed?.Invoke(this, EventArgs.Empty);
            });
        }
        catch (InvalidOperationException) { } // the tab is closing
    }

    private static Label DiscOutLabel() => new() { AutoSize = true, UseMnemonic = false, Font = Theme.Heading, Visible = false, Margin = new Padding(0, 2, 0, 6) };
    // In the disc's box, and beside the progress while the files are still being converted
    private readonly Label _discOut = DiscOutLabel(), _discOutBeside = DiscOutLabel();
    private string? _discOutOf;

    /// <summary>Says plainly that the disc is out (or stuck), until another goes in.</summary>
    private void ShowDiscOut(string drive, bool isOut)
    {
        _discOutOf = drive;
        var name = NameDriveDialog.Names.Called(drive);
        _discOut.Text = isOut ? $"\u23CF  Disc is out of {name}" : $"The disc did not come out of {name}. Press the button on the drive.";
        _discOutBeside.Text = isOut ? _discOut.Text + ". The drive is free for another disc (use a new tab)." : _discOut.Text;
        _discOut.ForeColor = _discOutBeside.ForeColor = isOut ? Theme.Good : Theme.Bad;
        _discOut.Visible = true;
        _discOutBeside.Visible = IsRunning;
    }

    private void HideDiscOut()
    {
        _discOutOf = null;
        _discOut.Visible = _discOutBeside.Visible = false;
    }

    // Off the UI thread: finding an existing folder reads the output drive. Only the newest answer is shown
    /// <summary>
    /// Sets the season and disc a series has reached, once per title and disc. Numbers the user
    /// set, or that are on the disc's label, are kept.
    /// </summary>
    private async Task GuessDiscAsync()
    {
        var title = _title.Text.Trim();
        var output = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        if (!_series.Checked || title.Length == 0 || output == null)
        {
            _guessNote.Visible = false;
            _guessedFor = null;
            return;
        }
        var bluray = _bluray.Checked;
        var year = _year.Text.Trim();
        var key = $"{title}|{year}|{LeaveYearOut}|{(_addId.Checked ? _imdbId : "")}|{output}|{bluray}|{_filledDisc}";
        if (key == _guessedFor || _discChosen || _resting || _cancellation != null)
            return;
        _guessedFor = key;
        var (season, disc, config, workRoot) = (_labelSeason, _labelDisc, _config, PickedWorkRoot);
        var (entered, other) = await FindFolderAsync(title, year);
        var guess = await Task.Run(() => SeriesProgress.Next(SeriesProgress.Find(title, output, bluray, config, other ?? entered, workRoot), season, disc));
        if (IsDisposed || key != _guessedFor || _discChosen || _resting || _cancellation != null)
            return;
        // The numbers guessed for another series mean nothing for this one
        if (guess != null)
            SetDisc(guess.Season, guess.Disc);
        else if ((_guess != null || _numbersUsed) && _labelSeason == 0 && _labelDisc == 0)
            SetDisc(1, 1);
        _numbersUsed = false;
        _guess = guess;
        ShowGuess();
    }

    private void SetDisc(int? season, int disc)
    {
        _settingDisc = true;
        try
        {
            _season.Season = season;
            _disc.Value = Math.Clamp(disc, (int)_disc.Minimum, (int)_disc.Maximum);
        }
        finally { _settingDisc = false; }
        // After a rip, the guess for the next disc leaves the finished one's name on the tab
        CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void DiscChosen()
    {
        if (!_settingDisc)
            FormChanged();
        if (_settingDisc)
            return;
        _discChosen = true;
        _guessNote.Visible = false;
    }

    private void ShowGuess()
    {
        _guessNote.Visible = _guess != null;
        if (_guess is not { } g)
            return;
        var text = $"Guessed: {g.Found}.";
        var other = g.OtherDisc > 0 ? $"Season {g.OtherSeason}, disc {g.OtherDisc} instead" : "";
        _guessNote.Text = $"{text} {other}".TrimEnd();
        _guessNote.LinkArea = other.Length > 0 ? new LinkArea(text.Length + 1, other.Length) : new LinkArea(0, 0);
    }

    // The two likely answers swap places, so a second click goes back
    private void UseOtherGuess()
    {
        if (_guess is not { OtherDisc: > 0 } g || _cancellation != null)
            return;
        SetDisc(g.OtherSeason, g.OtherDisc);
        _guess = g with { Season = g.OtherSeason, Disc = g.OtherDisc, OtherSeason = g.Season, OtherDisc = g.Disc };
        ShowGuess();
    }

    // A rip has ended: the form goes on showing that rip. Nothing is guessed or filled in, and no
    // other drive is picked, until a disc goes in or the user changes the title or the drive.
    private bool _resting;
    private bool _numbersUsed; // the season and disc are those of a finished rip

    private void Rest(RipResult result)
    {
        _resting = true;
        _guessNote.Visible = false;
        if (result != RipResult.Success)
            return; // probably the same disc again: its numbers stay
        _numbersUsed = true;
        _discChosen = false;
        _labelSeason = _labelDisc = 0;
    }

    private void EndRest()
    {
        if (!_resting)
            return;
        _resting = false;
        _guessedFor = null;
        _previewTimer.Start();
    }

    /// <summary>A disc went into one of these drives. It is for this tab when it is in front, or has that drive picked.</summary>
    public void DiscInserted(IReadOnlyCollection<string> drives, bool inFront)
    {
        if (_discOutOf != null && drives.Contains(_discOutOf, StringComparer.OrdinalIgnoreCase))
            HideDiscOut();
        if (drives.Count > 0 && (inFront || drives.Contains((_drive.SelectedItem as DriveItem)?.Letter ?? "", StringComparer.OrdinalIgnoreCase)))
            EndRest();
    }

    private async Task UpdatePreviewAsync()
    {
        var request = ++_previewRequest;
        var year = _year.Text.Trim();
        if (!MovieFolder.IsYear(year))
            year = "";
        var (folder, other) = await FindFolderAsync(_title.Text.Trim(), year);
        if (IsDisposed || request != _previewRequest)
            return;
        var options = new RipOptions
        {
            Title = _title.Text.Trim(),
            Year = year,
            Folder = folder,
            Series = _series.Checked,
            Season = _series.Checked ? _season.Season ?? 0 : 0,
            SpecialsSeason = _series.Checked && _season.Season == 0,
            Disc = (int)_disc.Value,
            OutputDrive = (_outputDrive.SelectedItem as DriveItem)?.Letter ?? string.Empty,
            WorkRoot = PickedWorkRoot,
            Queue = _queue.Checked,
            Bluray = _bluray.Checked,
            LibraryStyle = PickedStyle
        };
        var preview = await Task.Run(() => OutputPreview.Build(options, _config));
        if (IsDisposed || request != _previewRequest)
            return;
        if (other != null)
            preview = preview with { Note = $"\"{other}\" is there already - Start rip asks which to use" };
        _preview.Display(preview);
        _preview.SetTip(_tips, preview.Working);
        await ShowPosterAsync();
    }

    /// <summary>Shows the poster of the title in the boxes; none when the lookup found none for it.</summary>
    private async Task ShowPosterAsync()
    {
        var candidates = (_pickedTitle is { } picked ? new[] { picked } : Array.Empty<TitleCandidate>()).Concat(_suggested.Items.OfType<TitleCandidate>());
        var match = TitleLookup.WithPoster(candidates, _title.Text.Trim(), _year.Text.Trim(), _series.Checked);
        var url = match?.PosterUrl ?? "";
        if (url == _posterUrl)
            return;
        _posterUrl = url;
        _poster.Visible = false;
        if (match == null)
            return;
        if (!Posters.TryGetValue(url, out var image))
        {
            var file = await TitleLookup.FetchPosterAsync(url);
            // Not kept when it failed, so the next change tries again
            if (file == null)
            {
                if (_posterUrl == url)
                    _posterUrl = "";
                return;
            }
            try
            {
                using var stream = new MemoryStream(file);
                using var read = Image.FromStream(stream);
                image = new Bitmap(read);
            }
            catch (Exception ex) when (ex is ArgumentException or System.Runtime.InteropServices.ExternalException) { image = null; }
            Posters[url] = image;
        }
        if (IsDisposed || _posterUrl != url || image == null)
            return;
        _poster.Image = image;
        // As wide as the picture, so the border goes round it without gaps
        _poster.Width = Math.Clamp(_poster.Height * image.Width / Math.Max(1, image.Height), _poster.Height / 3, _poster.Height);
        _poster.AccessibleName = $"Poster: {match.Title}";
        _tips.SetToolTip(_poster, $"{match.Title}{(match.Year.Length > 0 ? $" ({match.Year})" : "")}. Only a picture to check by; it is not saved with the files");
        _poster.Visible = true;
        _poster.Parent?.PerformLayout(); // in its place at once, not over the heading for a moment
    }

    private const string JellyfinChoice = "Jellyfin (Film-Feature.mp4, extras folder)";
    private const string PlexChoice = "Plex (Film.mp4, Other folder)";

    private string PickedStyle => Equals(_libraryStyle.SelectedItem, PlexChoice) ? LibraryNaming.Plex : LibraryNaming.Jellyfin;

    private Card? _discCard, _titleCard, _outputCard;

    // A box that has to be filled in is opened first
    private void FocusIn(Control control)
    {
        var card = control == _drive ? _discCard : control == _outputDrive ? _outputCard : _titleCard;
        if (card != null)
            card.Open = true;
        control.Focus();
    }

    private EncodeQuality PickedQuality => _quality.SelectedItem as EncodeQuality ?? EncodeQuality.Standard;

    private void UpdateMakeDefaultQuality() => ShowDefaultLink(_makeDefaultQuality, PickedQuality.Key == _defaultQuality);

    // "Make default" beside the file naming, or "(default)" when it already is
    private void UpdateMakeDefaultStyle() =>
        ShowDefaultLink(_makeDefaultStyle, LibraryNaming.IsPlex(PickedStyle) == _config.PlexStyle);

    private void MakeStyleDefault()
    {
        var name = LibraryNaming.IsPlex(PickedStyle) ? "Plex" : "Jellyfin";
        _statusLabel.Text = _config.SaveLibraryStyle(PickedStyle)
            ? $"New tabs start with {name} file names. Files already ripped keep their names."
            : $"{RipConfig.FileName} could not be saved. {name} file names are used in this tab only.";
        UpdateMakeDefaultStyle();
    }

    private void SaveDefaults()
    {
        var disc = (_drive.SelectedItem as DriveItem)?.Letter;
        var output = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        var text = $"New tabs will start with:{Environment.NewLine}{Environment.NewLine}Disc drive: {(_drive.SelectedItem as DriveItem)?.Called ?? "(none)"}{Environment.NewLine}Save to: {(_outputDrive.SelectedItem as DriveItem)?.Called ?? "(none)"}{Environment.NewLine}File names for: {_libraryStyle.SelectedItem}{Environment.NewLine}Quality: {PickedQuality}{Environment.NewLine}Temporary files: {PickedWorkRoot}{Environment.NewLine}Queue the encode: {(_queue.Checked ? "on" : "off")}{Environment.NewLine}{Environment.NewLine}Save these? rip-disc.ps1 keeps its own defaults.";
        if (MessageBox.Show(this, text, "RipDisc - defaults", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        StoreDefaults(s =>
        {
            s.DiscDrive = disc ?? s.DiscDrive;
            s.OutputDrive = output ?? s.OutputDrive;
            s.QueueEncode = _queue.Checked;
            s.Quality = PickedQuality.Key;
            s.WorkRoot = PickedWorkRoot == _config.TempRoot ? null : PickedWorkRoot;
        });
        _defaultWorkRoot = PickedWorkRoot;
        UpdateMakeDefaultWorkRoot();
        _defaultQuality = PickedQuality.Key;
        UpdateMakeDefaultQuality();
        _config.DefaultInputDrive = disc ?? _config.DefaultInputDrive;
        _config.DefaultOutputDrive = output ?? _config.DefaultOutputDrive;
        UpdateMakeDefaultOutput();
        // Only when it changes: this one lives in the config file, not with the app's own defaults
        if (LibraryNaming.IsPlex(PickedStyle) != _config.PlexStyle)
            MakeStyleDefault();
    }

    /// <summary>A rip to a drive that is not the default: offers to make it so, once per drive.</summary>
    private void OfferOutputDefault(string drive)
    {
        // A folder is often for one kind of film: "Make default" is there for it, no question
        if (drive.Length == 0 || OutputLocation.IsFolder(drive) || !AppSettings.Load(AppSettings.DefaultPath).ShouldOfferOutputDrive(drive, SafeOutput(_config.DefaultOutputDrive)))
            return;
        var yes = MessageBox.Show(this, $"Make {(_outputDrive.SelectedItem as DriveItem)?.Called ?? drive} your default output drive? New tabs then start with it.{Environment.NewLine}{Environment.NewLine}No: it is not asked again for {drive}. \"Save as defaults\" changes it any time.",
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

    /// <summary>
    /// A name nobody has checked: not picked from a list, not used by a rip in this tab, no year
    /// typed with it, and no folder of that name from an earlier disc.
    /// </summary>
    private async Task<bool> ShouldOfferLookupAsync(string title, string year)
    {
        if (title.Equals(_settledTitle, StringComparison.OrdinalIgnoreCase))
            return false;
        if (year.Length > 0)
            return false;
        if (!_series.Checked)
            return MovieFolder.YearInTitle(title).Length == 0 && !HasFolderFromEarlierDisc(title);
        var output = (_outputDrive.SelectedItem as DriveItem)?.Letter ?? _config.DefaultOutputDrive;
        var (bluray, config, workRoot) = (_bluray.Checked, _config, PickedWorkRoot);
        _start.Enabled = false;
        try
        {
            var (entered, other) = await FindFolderAsync(title, year);
            return (await Task.Run(() => SeriesProgress.Find(title, output, bluray, config, other ?? entered, workRoot))).Count == 0;
        }
        finally { _start.Enabled = !IsRunning; }
    }

    // Tag: true = look it up, false = use the name as it is, none = cancelled
    private static TaskDialogPage LookupQuestion(string title, bool series)
    {
        var lookUp = new TaskDialogButton("Look it up") { Tag = true };
        var keep = new TaskDialogButton("Use this name") { Tag = false };
        return new TaskDialogPage
        {
            Caption = "RipDisc",
            Heading = $"Look up \"{title}\" first?",
            Text = $"The name has not been checked yet. The {(series ? "series'" : "film's")} folder and files are named after it.",
            AllowCancel = true,
            Buttons = { lookUp, keep, TaskDialogButton.Cancel },
            DefaultButton = lookUp
        };
    }

    /// <summary>Asks IMDb for the title and year and fills both boxes. False when cancelled.</summary>
    private bool LookUpTitle()
    {
        using var dialog = new TitleLookupDialog(_title.Text.Trim(), _year.Text.Trim(), new TitleLookup());
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return false;
        _pickedTitle = dialog.Picked ?? _pickedTitle;
        _lookedUpTitle = dialog.PickedTitle.Trim();
        _title.Text = dialog.PickedTitle;
        _year.Text = _lookedUpYear = dialog.PickedYear;
        SetImdbId(dialog.PickedImdbId);
        _settledTitle = _title.Text.Trim();
        TitlePicked();
        // Unticked only if a pick ticked it: a film picked while the user has it ticked may be a series IMDb lacks
        if (dialog.PickedSeries && !_series.Checked)
            _series.Checked = _seriesFromSuggestion = true;
        else if (dialog.Picked is { IsSeries: false } && _seriesFromSuggestion)
            _series.Checked = _seriesFromSuggestion = false;
        FormChanged(); // also when the title was the same already
        return true;
    }

    /// <summary>Disc 2 of a film goes in Disc 1's folder, whose name settles the year.</summary>
    private bool HasFolderFromEarlierDisc(string title) =>
        _disc.Value > 1 && _outputDrive.SelectedItem is DriveItem output && MovieFolder.FindExisting(OutputLocation.LibraryFolder(output.Letter, series: false, _bluray.Checked), title) != null;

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
        _rip = new RipName("Encode queue", "");
        _ripDrive = "";
        await RunAsync("Processing encode queue", (ui, token) =>
        {
            _logLocation = _config.LogDirectory; // one log per job
            var processor = new QueueProcessor(_config, ui) { OpenFolderWhenDone = false };
            var result = processor.ProcessAll(token);
            return (result, processor.FoldersToOpen, processor.Summary);
        });
    }

    private async Task RunAsync(string description, Func<IRipUI, CancellationToken, (RipResult Result, IReadOnlyList<string> Folders, RipSummary Summary)> work)
    {
        if (_cancellation != null)
            return;

        _lastResult = null;
        _finished.Visible = false;
        HideDiscOut();
        var started = Environment.TickCount64;
        _resting = false;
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
        var summary = new RipSummary();
        try
        {
            (result, folders, summary) = await Task.Run(() => work(ui, token));
        }
        catch (Exception ex)
        {
            AppendLog($"Unexpected error: {ex.Message}", MessageKind.Error);
            result = RipResult.Failed;
            summary = new RipSummary { Problem = ex.Message };
        }
        finally
        {
            _cancellation.Dispose();
            _cancellation = null;
            _claims.Release(this);
        }

        _lastResult = result;
        if (_queueRun)
            _rip = new RipName("Encode queue", ""); // not the last job's name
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
        if (!_queueRun)
            Rest(result);
        // A disc change during the rip marked this tab's own drive as busy; it is not any more
        _ = RefreshOpticalDrivesAsync();

        // After Cancel the tab or window may be closing: leave it alone, the log names the folder
        if (token.IsCancellationRequested || result == RipResult.Cancelled)
            return;
        var took = TimeSpan.FromMilliseconds(Environment.TickCount64 - started);
        // Nothing to tell when the queue was empty
        var canName = result == RipResult.Success
            ? folders.Where(f => (SeriesRenamer.IsSeriesFolder(f) || SeriesExtras.IsExtrasFolder(f)) && Directory.Exists(f)).ToList() : new List<string>();
        _lastSeriesFolder = canName.FirstOrDefault(SeriesRenamer.IsSeriesFolder) ?? _lastSeriesFolder;
        var toName = _offerNames.Checked ? canName : new List<string>();
        var wait = toName.SelectMany(EarlierDiscsBeingRipped).Distinct().ToList();
        if (summary.Rips > 0 || summary.Problem != null)
            _finished.Show(summary, TabRip is var rip ? $"{rip.Title} {rip.Detail}".TrimEnd() : "", took, result == RipResult.Failed, folders, _logLocation,
                wait.Count > 0 ? $"The names are offered when {string.Join(" and ", wait)} is finished too: the episode numbers follow on from it." : null, canName);
        var what = (_queueRun ? "The encode queue has finished." : $"\"{_title.Text.Trim()}\" has finished.")
            + (summary.Rips > 0 ? $"{Environment.NewLine}{summary.Details(took)}" : "");
        if (wait.Count > 0)
        {
            ShowFinishedFolders(result, folders, what);
            _ = NameWhenEarlierDiscsAreDoneAsync(toName);
        }
        else if (toName.Count > 0)
            _ = NameThenShowAsync(toName, result, folders, what);
        else
            ShowFinishedFolders(result, folders, what);
    }

    private string? _lastSeriesFolder;

    /// <summary>"Disc1": earlier discs of the same season that a tab is still ripping.</summary>
    private IEnumerable<string> EarlierDiscsBeingRipped(string folder) =>
        SeriesRenamer.EarlierDiscs(folder, Path.GetDirectoryName(folder.TrimEnd('\\')) is { } season ? _claims.SavingInto(season) : Array.Empty<string>());

    private async Task NameWhenEarlierDiscsAreDoneAsync(IReadOnlyList<string> folders)
    {
        foreach (var folder in folders)
        {
            while (!IsDisposed && EarlierDiscsBeingRipped(folder).Any())
                await Task.Delay(TimeSpan.FromSeconds(3));
            if (IsDisposed)
                return;
            await NameAsync(folder, asked: false);
        }
    }

    // The tab is free for the next disc meanwhile
    private async Task NameThenShowAsync(IReadOnlyList<string> toName, RipResult result, IReadOnlyList<string> folders, string what)
    {
        foreach (var folder in toName)
            await NameAsync(folder, asked: false);
        // Not in the middle of the next rip
        if (!IsDisposed && !IsRunning)
            ShowFinishedFolders(result, folders, what);
    }

    private Task NameAsync(string folder, bool asked) => SeriesExtras.IsExtrasFolder(folder) ? NameExtrasAsync(folder, asked) : NameEpisodesAsync(folder, asked);

    /// <summary>The extras in a series' Season 0 folder: the user says what each one is.</summary>
    private async Task NameExtrasAsync(string folder, bool asked)
    {
        if (RenameWindow.For(folder) is { } already)
        {
            if (already.Visible)
                already.Activate();
            return;
        }
        using var dialog = new NameExtrasDialog(folder) { Busy = () => _claims.IsSavingInto(folder) };
        void CloseWithTab(object? s, EventArgs e) => dialog.Close();
        Disposed += CloseWithTab;
        var count = await dialog.LoadAsync();
        if (IsDisposed || dialog.IsDisposed)
            return;
        if ((count > 0 || asked) && FindForm() is { } window)
        {
            await dialog.ShowAsync(window, quiet: !asked);
            if (IsDisposed)
                return;
        }
        Disposed -= CloseWithTab;
        if (dialog.Renamed == 0)
        {
            AppendLog($"Extras not renamed: {(count > 0 ? folder : dialog.Message)}", MessageKind.Detail);
            return;
        }
        AppendLog($"Renamed {dialog.Renamed} file(s) in {folder}", MessageKind.Success);
        AppendLog("To undo: right-click undo-rename.ps1 in that folder and choose Run with PowerShell", MessageKind.Detail);
        if (asked)
            ShowFinishedFolders(RipResult.Success, new[] { folder }, $"{dialog.Renamed} file(s) renamed.", "renamed");
    }

    /// <summary>Shows the names the episodes would get, and renames them when the user agrees.</summary>
    /// <param name="asked">The user pressed the button; otherwise it is offered after a rip, and only when there is something to rename.</param>
    private async Task NameEpisodesAsync(string folder, bool asked, IReadOnlyDictionary<string, string>? kinds = null)
    {
        if (RenameWindow.For(folder) is { } already)
        {
            if (already.Visible)
                already.Activate();
            return;
        }
        using var dialog = new RenameEpisodesDialog(new SeriesRenamer(_config), folder, AppSettings.Load(AppSettings.DefaultPath).AddEpisodeNames)
        {
            Kinds = kinds ?? new Dictionary<string, string>(),
            NamesChosen = on => AppSettings.Update(AppSettings.DefaultPath, s => s.AddEpisodeNames = on),
            Busy = () => _claims.SavingInto(folder),
            NotFinished = () => EarlierDiscsBeingRipped(folder).ToList()
        };
        void CloseWithTab(object? s, EventArgs e) => dialog.Close();
        Disposed += CloseWithTab;
        const string reading = "Reading the episodes' lengths - their new names open in a window when ready";
        var before = _statusLabel.Text;
        _statusLabel.Text = reading;
        var count = await dialog.LoadAsync();
        if (IsDisposed || dialog.IsDisposed)
            return;
        if (_statusLabel.Text == reading)
            _statusLabel.Text = before;
        if (!asked && count is null or 0)
        {
            AppendLog($"Episodes not renamed: {dialog.Message}", count == null ? MessageKind.Warning : MessageKind.Detail);
            Disposed -= CloseWithTab;
            return;
        }
        if (FindForm() is not { } window)
            return;
        await dialog.ShowAsync(window, quiet: !asked);
        if (IsDisposed)
            return;
        Disposed -= CloseWithTab;
        if (dialog.Done is { } done)
        {
            AppendLog($"Renamed {done.Renamed} file(s) in {folder}{(done.Skipped > 0 ? $", skipped {done.Skipped}" : "")}", done.Renamed > 0 ? MessageKind.Success : MessageKind.Warning);
            if (done.LockedText() is { Length: > 0 } locked)
            {
                AppendLog(locked, MessageKind.Warning);
                _ = AskAgainWhenFreeAsync(folder, done.Locked!, dialog.Kinds);
            }
            if (done.Renamed > 0)
                AppendLog("To undo: right-click undo-rename.ps1 in that folder and choose Run with PowerShell", MessageKind.Detail);
            // After a rip its own question follows
            if (asked && done.Renamed > 0)
                ShowFinishedFolders(RipResult.Success, new[] { folder }, $"{done.Renamed} file(s) renamed.", "renamed");
        }
        else
        {
            AppendLog($"Episodes not renamed: {folder}", MessageKind.Detail);
        }
    }

    /// <summary>Offers the rest of a folder's names again once the files that were in use are closed.</summary>
    private async Task AskAgainWhenFreeAsync(string folder, IReadOnlyList<LockedFile> files, IReadOnlyDictionary<string, string> kinds)
    {
        // Free already: the user closed the window without wanting them
        if (!files.Any(f => FileUse.InUse(f.Path)))
            return;
        AppendLog("The names are offered again when it is closed.", MessageKind.Detail);
        while (!IsDisposed && files.Any(f => FileUse.InUse(f.Path)))
            await Task.Delay(TimeSpan.FromSeconds(3));
        if (!IsDisposed && files.Any(f => File.Exists(f.Path)))
            await NameEpisodesAsync(folder, asked: false, kinds);
    }

    /// <summary>Whether Help can open this here now; most of the form is locked while a rip runs.</summary>
    internal bool CanGoTo(HelpAction action) => !IsRunning || action is
        HelpAction.RenameEpisodes or HelpAction.CancelRip or HelpAction.OpenWhenDone or HelpAction.DriveName or HelpAction.SaveDefaults;

    /// <summary>Opens the function picked in Help, or points to its place in the form. It never starts or stops a rip itself.</summary>
    internal void GoTo(HelpAction action)
    {
        switch (action)
        {
            case HelpAction.RenameEpisodes: PickFolderToRename(); break;
            case HelpAction.OutputFolder: PickOutputFolder(); break;
            case HelpAction.DiscDrive: PointTo(_drive, "Pick the drive with your disc", _discCard); break;
            case HelpAction.Eject: PointTo(_eject, "Opens the drive picked here", _discCard); break;
            case HelpAction.FromDisc: PointTo(_fromDisc, "Fills in the title from the disc", _discCard); break;
            case HelpAction.DriveName: PointTo(_nameDisc, "Click to name this drive", _discCard); break;
            case HelpAction.Title: PointTo(_title, "Type the title, then Look up...", _titleCard); break;
            case HelpAction.Series: PointTo(_series, "Tick for a series, then set Season and Disc", _titleCard); break;
            case HelpAction.NameWhenDone when !_series.Checked: PointTo(_series, "Tick TV series first; the choice then appears below", _titleCard); break;
            case HelpAction.NameWhenDone: PointTo(_offerNames, "Tick to be offered the names after each rip", _titleCard); break;
            case HelpAction.OutputPlace: PointTo(_outputDrive, "Pick where the finished files go", _outputCard); break;
            case HelpAction.TemporaryFiles: PointTo(_workRoot, "Pick where the large temporary files go", _outputCard); break;
            case HelpAction.LibraryStyle: PointTo(_libraryStyle, "Pick Jellyfin or Plex", _outputCard); break;
            case HelpAction.Quality: PointTo(_quality, "Pick the quality", _outputCard); break;
            case HelpAction.Bluray: PointTo(_bluray, "Tick for a Blu-ray", _outputCard); break;
            case HelpAction.EncodeLater: PointTo(_queue, "Tick to encode later", _outputCard); break;
            case HelpAction.OpenWhenDone: PointTo(_openWhenDone, "Tick to open the folder without being asked", _outputCard); break;
            case HelpAction.StartRip: PointTo(_start, "Check the title, then click to start"); break;
            case HelpAction.CancelRip when !IsRunning: PointTo(_start, "No rip is running in this tab"); break;
            case HelpAction.CancelRip: PointTo(_cancel, "Click to stop this rip"); break;
            case HelpAction.ProcessQueue: PointTo(_processQueue, "Click to encode everything that is waiting"); break;
            case HelpAction.SaveDefaults: PointTo(_saveDefaults, "Click to start new tabs like this one"); break;
        }
    }

    // Opens the box it is in, brings it into view and says what to do there
    private void PointTo(Control control, string hint, Card? box = null)
    {
        if (box != null)
            box.Open = true;
        for (var parent = control.Parent; parent != null; parent = parent.Parent)
            (parent as ScrollArea)?.BringToMiddle(control);
        control.Focus();
        HintBubble.Show(control, hint, this);
    }

    private void PickFolderToRename()
    {
        var root = $@"{(_outputDrive.SelectedItem as DriveItem)?.Letter}\Series";
        var mine = Path.Combine(root, _title.Text.Trim());
        using var picker = new FolderBrowserDialog
        {
            Description = "Pick the series, season or disc folder to name", UseDescriptionForTitle = true, ShowNewFolderButton = false,
            // The disc just finished, ready to accept; otherwise the series
            InitialDirectory = _lastSeriesFolder is { } last && Directory.Exists(last) ? last : _title.Text.Trim().Length > 0 && Directory.Exists(mine) ? mine : root
        };
        if (picker.ShowDialog(this) == DialogResult.OK)
            _ = NameAsync(picker.SelectedPath, asked: true);
    }

    /// <summary>
    /// Opens the finished files' folder, or asks when the tick box is off. A failed rip opens
    /// its leftovers only when the box is on; it never asks, as the log already says where they are.
    /// </summary>
    private void ShowFinishedFolders(RipResult result, IReadOnlyList<string> folders, string what, string files = "finished")
    {
        var existing = folders.Where(Directory.Exists).ToList();
        if (existing.Count == 0)
            return;

        if (!_openWhenDone.Checked)
        {
            if (result != RipResult.Success)
                return;
            RequestAttention();
            var answer = MessageBox.Show(this, FormSummary.OpenQuestion(what, existing, files), $"RipDisc - {files}", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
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
        _start.Text = running ? "Starting..." : "Start rip";
        _start.Progress = running ? 0 : null;
        _processQueue.Enabled = !running;
        _cancel.Enabled = running;
        _year.Enabled = _addYear.Enabled = _addId.Enabled = !running;
        foreach (Control c in new Control[] { _title, _lookUp, _fromDisc, _series, _disc, _drive, _outputDrive, _pickFolder, _workRoot, _pickWorkRoot, _libraryStyle, _quality, _queue, _bluray, _suggested, _guessNote })
            c.Enabled = !running;
        _useSuggestion.Enabled = !running && _suggested.SelectedItem is TitleCandidate;
        _season.Enabled = !running && _series.Checked;
    }

    /// <summary>
    /// The tab's caption: the title (or "New rip"), with the progress while a rip runs and a
    /// mark once it has finished (tick, cross, or square for cancelled).
    /// </summary>
    // The rip this tab is doing or has just done; null while the form is being filled in
    private RipName? _rip;

    // The title last picked from a look-up, and what the tab is called because of it
    private string? _lookedUpTitle;
    private RipName? _picked;

    // The drive of that rip, which stays when it is done; empty for the queue. And the form's drive
    private string _ripDrive = "";
    private string _formDrive = "";
    private string TabDrive => _rip != null ? _ripDrive : _formDrive;

    // The drives are read again by themselves, and may pick another: a tab nobody looks at keeps
    // its name, and catches up when it comes to the front
    private void NoteDrive()
    {
        if ((_drive.SelectedItem as DriveItem)?.Letter is not { Length: > 0 } letter || letter == _formDrive || (!Visible && _formDrive.Length > 0))
            return;
        _formDrive = letter;
        CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    private RipName TabRip => _rip ?? _picked ?? new RipName("", "");

    public string CaptionDetail => RipName.TabEnd(TabRip.Title.Length > 0 ? TabRip.Detail : "", TabDrive);

    // A tab is named after its rip, or a title that was looked up. A disc going in or typing does
    // not rename it, and nothing does while another tab is in front.
    private void FormChanged()
    {
        if (IsRunning || !Visible)
            return;
        var lookedUp = _title.Text.Trim().Length > 0 && _title.Text.Trim() == _lookedUpTitle;
        if (!lookedUp && _picked == null)
            return;
        _picked = lookedUp ? RipName.Of(_title.Text.Trim(), _series.Checked, _season.Season, (int)_disc.Value) : null;
        if (lookedUp)
        {
            _rip = null;
            _lastResult = null;
        }
        CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    public string Caption
    {
        get
        {
            var name = TabRip;
            var title = $"{(name.Title.Length > 0 ? name.Title : "New rip")} {CaptionDetail}".TrimEnd();
            if (IsRunning)
                return (_stalled ? "STALLED " : _hasProgress ? $"{(int)_overall}% " : "\u25B6 ") + title;
            return _lastResult switch
            {
                RipResult.Success => "\u2713 " + title,
                RipResult.Failed => "\u2717 " + title,
                RipResult.Cancelled => "\u25A0 " + title,
                _ => title
            };
        }
    }

    public string? LogLocation => _logLocation;
    private volatile string? _logLocation;

    /// <summary>The current status line, for the window title.</summary>
    public string Status => _statusLabel.Text ?? "";

    internal void RequestAttention() => AttentionNeeded?.Invoke(this, EventArgs.Empty);

    // Reads past logs off the UI thread; until it answers, the defaults are used
    private void ReadEncodeRatio()
    {
        var bluray = _ripIsBluray;
        var logs = _config.LogDirectory;
        _ = Task.Run(() => RipTimeHistory.EncodeToRipRatio(logs, bluray, quality: _ripQuality)).ContinueWith(t =>
        {
            if (t.IsCompletedSuccessfully && _ripIsBluray == bluray)
                _encodeRatio = t.Result;
        }, TaskScheduler.Default);
    }

    // "Make default" beside the output drive, or "(default)" when it already is
    private void NameDrive(ComboBox list)
    {
        if (list.SelectedItem is DriveItem drive && !NameDriveDialog.Ask(this, drive.Letter, drive.Called))
            _statusLabel.Text = "The name could not be saved. It lasts until RipDisc is closed.";
    }

    // Named in any tab: show it here too
    private void DriveNamesChanged(object? sender, EventArgs e)
    {
        _suppressDriveChanged = true;
        try
        {
            NameDriveDialog.Redraw(_drive);
            NameDriveDialog.Redraw(_outputDrive);
        }
        finally { _suppressDriveChanged = false; }
    }

    private void UpdateMakeDefaultOutput()
    {
        var picked = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        var isDefault = picked != null && string.Equals(picked, SafeOutput(_config.DefaultOutputDrive), StringComparison.OrdinalIgnoreCase);
        ShowDefaultLink(_makeDefaultOutput, isDefault);
        _makeDefaultOutput.Visible = picked != null;
        _nameOutput.Visible = picked != null && !OutputLocation.IsFolder(picked);
    }

    private static void ShowDefaultLink(LinkLabel link, bool isDefault)
    {
        link.Text = isDefault ? "(default)" : "Make default";
        link.LinkArea = isDefault ? new LinkArea(0, 0) : new LinkArea(0, link.Text.Length);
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
        _stalled = false;
        _overall = 0;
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
        _stalled = false;
        if (update.Scanning)
        {
            _start.Text = "Reading the disc...";
            _progressText.Text = "Reading the disc (MakeMKV) - ripping starts after this";
            _progressPanel.Visible = true;
            return;
        }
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
        var overallBefore = _overall;
        ShowOverall(update.Tool == ProgressTool.HandBrake, overall);
        var captionChanges = (int)_overall != (int)overallBefore || !_hasProgress;
        _progressBar.Value = value;
        _progressText.Text = text;
        _progressPanel.Visible = _hasProgress = true;
        if (captionChanges)
            CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>MakeMKV has got nowhere for this long, or works again (null).</summary>
    internal void ShowStalled(TimeSpan? idle)
    {
        if (!IsRunning)
            return;
        if (idle is not { } time)
        {
            _stalled = false;
            _progressText.Text = "MakeMKV is working again";
            CaptionChanged?.Invoke(this, EventArgs.Empty);
            return;
        }
        _progressText.Text = $"STALLED - nothing from the disc for {ToolProgress.FormatDuration(time)}. The log below says what to try.";
        _progressPanel.Visible = true;
        if (_stalled)
            return;
        _stalled = true;
        System.Media.SystemSounds.Exclamation.Play();
        CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    // The Start button fills up as the whole job gets on: ripping and encoding together
    private void ShowOverall(bool encoding, double stagePercent)
    {
        if (_queueRun)
            _overall = stagePercent; // of the job being encoded; each one starts again
        else
        {
            var ratio = _ripOnly ? 0 : _encodeRatio ?? (_ripIsBluray ? RipTimeHistory.DefaultBlurayRatio : RipTimeHistory.DefaultDvdRatio);
            // Never backwards, also when a disc turns out to be a Blu-ray half-way
            _overall = Math.Max(_overall, RipTimeHistory.OverallPercent(encoding, stagePercent, ratio));
        }
        _start.Progress = (int)Math.Round(_overall * 10);
        _start.Text = $"{(encoding ? "Encoding" : "Ripping")} - {(int)_overall}%{(_queueRun ? "" : " overall")}";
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

        _log.Append(message, kind);
    }

    /// <summary>A line MakeMKV or HandBrake printed; the log hides these until asked.</summary>
    internal void AppendToolOutput(string line) => _log.AppendTool(line);

    internal void SetRipStatus(string status)
    {
        if (IsRunning && RipName.FromStatus(status) is { } rip)
            _rip = rip;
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

    private List<string> MusicDrives() => _drive.Items.Cast<DriveItem>().Where(d => d.Kind == DiscKind.AudioCd && !d.Busy).Select(d => d.Letter).ToList();

    /// <summary>What a Music tab in this one's place starts with: a drive with a music CD, if there is one.</summary>
    internal MusicTabRequest MusicRequest()
    {
        var drives = MusicDrives();
        var picked = (_drive.SelectedItem as DriveItem)?.Letter;
        return new MusicTabRequest(picked != null && drives.Contains(picked) ? picked : drives.FirstOrDefault() ?? "", drives, null, false);
    }

    private void OfferRipAudio(DriveItem item)
    {
        var musicDrives = MusicDrives();
        var output = (_outputDrive.SelectedItem as DriveItem)?.Letter;
        var others = musicDrives.Where(d => d != item.Letter).ToList();
        var also = others.Count > 0 ? $" There is also a music CD in {string.Join(", ", others)}." : "";

        var closeThis = new TaskDialogButton("Music tab, close this tab") { Tag = 1 };
        var keepThis = new TaskDialogButton("Music tab, keep this tab") { Tag = 2 };
        var page = new TaskDialogPage
        {
            Caption = "RipDisc - music CD",
            Heading = $"{item.Called} holds a music CD",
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
        AppendLog($"{item.Called} holds a music CD - opening a Music tab for it.", MessageKind.Success);
        MusicTabRequested?.Invoke(this, new MusicTabRequest(item.Letter, musicDrives, output, CloseRequestingTab: choice == 1));
    }

    // This tab may close for the Music tab: nothing running, and no title typed (nothing to lose)
    private bool CanBeClosedForMusic => !IsRunning && (_title.Text.Trim().Length == 0 || _title.Text.Trim() == _autoTitle);

    private sealed record DriveItem(string Letter, string State, string? Label, DiscKind Kind = DiscKind.Unknown, bool Busy = false, bool Unsure = false, Task<DriveItem?>? LateRead = null, bool Missing = false, string? DiskLabel = null)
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

        /// <summary>"Elements (F:)"</summary>
        public string Called => NameDriveDialog.Names.Called(Letter, DiskLabel);

        public override string ToString() => Called + State;
    }
}
