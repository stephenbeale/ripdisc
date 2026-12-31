using System.Diagnostics;
using System.Text;
using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// A Music tab: rips a music CD, or an audiobook or course on CDs, with ripaudio's rip-audio.ps1, run with no questions
/// (-Unattended) and its output shown here. Every rip-audio.ps1 option is on the form.
/// The music logic stays in ripaudio; this tab only collects the options and shows progress.
/// </summary>
internal sealed class AudioSessionControl : UserControl, ITabSession
{
    private static readonly (string Label, string Value)[] Formats =
    {
        ("FLAC - lossless (recommended)", "flac"),
        ("MP3", "mp3"),
        ("FLAC + MP3", "flac,mp3"),
        ("Opus", "opus"),
        ("AAC", "aac"),
        ("ALAC - Apple lossless", "alac"),
        ("WAV - uncompressed", "wav"),
    };

    private readonly RunClaims _claims;
    private readonly RipConfig _config;
    private readonly string? _script;
    private readonly MusicSetupCard _setup = new() { Dock = DockStyle.Fill, Margin = Padding.Empty, Visible = false };

    private readonly ComboBox _kind = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320, AccessibleName = "What is on the CD" };
    private readonly Label _albumCaption = Card.Caption("Album"), _artistCaption = Card.Caption("Artist"), _discCaption = Card.Caption(""), _ofCaption = Card.Caption("of");
    private readonly NumericUpDown _total = new() { Minimum = 0, Maximum = 99, Width = 60, AccessibleName = "Discs in the set" };
    private readonly FlatButton _lookup = new() { Text = "Look up...", AccessibleName = "Look up the title" };
    private readonly FlatButton _pickFolder = new() { Text = "Folder..." };
    // What is on the CD, from its list of tracks and MusicBrainz
    private readonly Label _contents = new() { AutoSize = true, UseMnemonic = false, Font = Theme.Small, ForeColor = Theme.Muted, Margin = new Padding(0, 2, 0, 4), AccessibleName = "On the CD" };
    private int _contentsAsked;
    private (string Drive, string DiscId)? _cd; // the CD last looked at
    // What the app filled in from the CD; anything else in the boxes was typed and stays
    private MusicGuess? _guess;
    private string? _guessedDisc;
    private static readonly Dictionary<string, IReadOnlyList<MusicMatch>> KnownDiscs = new();
    internal Func<string, CdToc?> ReadToc { get; set; } = CdToc.Read;
    private readonly Label _place = new() { AutoSize = true, UseMnemonic = false, Font = Theme.Small, ForeColor = Theme.Muted, Margin = new Padding(0, 2, 0, 4) };
    // Looks in the title's folder once the typing stops
    private readonly System.Windows.Forms.Timer _lookSoon = new() { Interval = 400 };
    private Card _discCard = null!;
    private bool _filling, _discChosen, _formatChosen;
    private RipAudioOptions _ripping = new();
    private readonly ComboBox _drive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly ComboBox _outputDrive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly ComboBox _format = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly CheckBox _defaultFormat = new() { Text = "Default", AutoSize = true, AutoCheck = false, Margin = new Padding(8, 4, 3, 0) };
    private readonly ComboBox _quality = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 110 };
    private readonly CheckBox _coverArt = new() { Text = "Cover art (download and embed)", AutoSize = true, Checked = true };
    private readonly TextBox _album = new() { Width = 320, PlaceholderText = "blank = find it from the disc" };
    private readonly TextBox _artist = new() { Width = 320, PlaceholderText = "blank = find it from the disc" };
    private readonly NumericUpDown _discNum = new() { Minimum = 0, Maximum = 99, Width = 60 };
    private readonly ComboBox _paranoia = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 200 };
    private readonly NumericUpDown _retries = new() { Minimum = 0, Maximum = 100, Width = 60 };
    private readonly CheckBox _requireMb = new() { Text = "Only rip with MusicBrainz names", AutoSize = true };
    private readonly CheckBox _ebay = new() { Text = "eBay sold-prices link at the end", AutoSize = true };
    private readonly CheckBox _queue = new() { Text = "Queue only (rip later)", AutoSize = true };
    private readonly FlatButton _start = new() { Text = "Rip CD", Primary = true, Font = Theme.Heading, MinimumSize = new Size(0, 40) };
    private readonly FlatButton _cancel = new() { Text = "Cancel", MinimumSize = new Size(84, 40), Enabled = false };
    private readonly FlatButton _processQueue = new() { Text = "Process queue", Font = Theme.Small };
    private readonly ToolTip _tips = new();
    private readonly LogView _log = new(toolOutputToggle: false) { Dock = DockStyle.Fill, Margin = Padding.Empty };
    private readonly EjectButton _eject;
    private readonly ToolStripStatusLabel _statusLabel = new() { Text = "Ready", Spring = true, TextAlign = ContentAlignment.MiddleLeft };

    private Process? _process;
    private bool _stopping;
    private string _caption = "\u266A Music";

    public event EventHandler? OtherKindWanted;
    public event EventHandler? CaptionChanged;
    public string CaptionDetail => RipName.TabEnd("", _ripDrive ?? _formDrive);
    // The drive of the rip the tab is named after, which stays when it is done; null before any rip. And the form's drive
    private string? _ripDrive;
    private string _formDrive = "";

    // The drives are read again by themselves, and may pick another: a tab nobody looks at keeps
    // its name, and catches up when it comes to the front
    private void NoteDrive()
    {
        if (_drive.SelectedItem as string is not { Length: > 0 } letter || letter == _formDrive || (!Visible && _formDrive.Length > 0))
            return;
        _formDrive = letter;
        CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    private string AlbumOrMusic => _album.Text.Trim() is { Length: > 0 } album ? album : "Music CD";
    public event EventHandler? RunningChanged;
    public event EventHandler? AttentionNeeded;
    // A CD is read until the very end, so its drive is only free when the run is over
    public event EventHandler? DriveFreed { add { } remove { } }

    public string TabName { get; set; } = "a Music tab";
    public bool IsRunning => _process != null;
    public double? Progress { get; private set; }
    public bool Failed { get; private set; }
    public event EventHandler<string>? LogRequested;
    // Shown when the CD is done, until the next one starts
    private readonly FinishedCard _finished = new() { Dock = DockStyle.Fill, Visible = false };
    private MusicOutcome _outcome = new();
    private long _started;
    private bool _queueing; // only adding an album to the queue: nothing to sum up
    public Button StartButton => _start;
    public string Caption => $"{_caption} {CaptionDetail}".TrimEnd();
    public string Status => _statusLabel.Text ?? "";

    public AudioSessionControl(RunClaims claims, IReadOnlyList<string> musicDrives, string? drive, string? outputDrive)
    {
        _claims = claims;
        _config = RipConfig.Load();
        // new object(): this tab's own rip counts as busy too
        _eject = new EjectButton(() => _drive.SelectedItem as string, () => DrivesBusy.FindAsync(_claims, new object(), _config.LogDirectory), text => _statusLabel.Text = text);
        _script = RipAudioLauncher.ScriptToRun(_config.RipAudioPath, AppContext.BaseDirectory, _config.SourcePath);
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = Theme.Body;
        BackColor = Theme.Window;
        Dock = DockStyle.Fill;
        var held = LayoutOnce.Build(this, BuildLayout);

        foreach (var (label, _) in Formats)
            _format.Items.Add(label);
        _format.SelectedIndex = 0;
        _quality.Items.AddRange(new object[] { "Default", "128 kbps", "192 kbps", "256 kbps", "320 kbps" });
        _quality.SelectedIndex = 0;
        _paranoia.Items.AddRange(new object[] { "Default (3, most careful)", "0 - fastest", "1", "2", "3 - most careful" });
        _paranoia.SelectedIndex = 0;
        _format.SelectedIndexChanged += (_, _) => { UpdateQuality(); ShowDefaultFormat(); };
        _quality.SelectedIndexChanged += (_, _) => ShowDefaultFormat();
        _defaultFormat.Click += (_, _) => ToggleDefaultFormat();
        _format.SelectionChangeCommitted += (_, _) => _formatChosen = true;
        _queue.CheckedChanged += (_, _) => _drive.Enabled = !_queue.Checked && !IsRunning;
        UpdateQuality();

        // The items are letters; the list shows the drives' names
        _drive.FormattingEnabled = true;
        _drive.Format += (_, e) => e.Value = NameDriveDialog.Names.Called((string)e.ListItem!);
        NameDriveDialog.Names.Changed += DriveNamesChanged;
        Disposed += (_, _) => NameDriveDialog.Names.Changed -= DriveNamesChanged;
        foreach (var d in musicDrives.Distinct(StringComparer.OrdinalIgnoreCase))
            _drive.Items.Add(d);
        if (drive != null && !_drive.Items.Contains(drive))
            _drive.Items.Insert(0, drive);
        foreach (var d in DriveInfo.GetDrives().Where(d => d.DriveType == DriveType.CDRom))
        {
            var letter = d.Name.TrimEnd('\\');
            if (!_drive.Items.Cast<string>().Contains(letter, StringComparer.OrdinalIgnoreCase))
                _drive.Items.Add(letter);
        }
        _drive.SelectedItem = drive ?? (_drive.Items.Count > 0 ? _drive.Items[0] : null);
        if (_drive.SelectedIndex < 0 && _drive.Items.Count > 0)
            _drive.SelectedIndex = 0;

        foreach (var d in DriveInfo.GetDrives().Where(d => d.DriveType is DriveType.Fixed or DriveType.Removable or DriveType.Network))
            _outputDrive.Items.Add(Describe(d));
        _givenOutput = outputDrive;
        _kind.Items.AddRange(new object[] { "Music", "Audiobook or course" });
        _kind.SelectedIndex = 0;
        ShowKind();
        _kind.SelectedIndexChanged += (_, _) => ShowKind();
        _drive.SelectedIndexChanged += async (_, _) => await ShowContentsAsync();
        NoteDrive();
        _drive.SelectedIndexChanged += (_, _) => NoteDrive();
        VisibleChanged += (_, _) => NoteDrive();
        Load += async (_, _) => await ShowContentsAsync();
        _lookSoon.Tick += async (_, _) => { _lookSoon.Stop(); await ShowPlaceAsync(); };
        foreach (var box in new[] { _album, _artist })
            box.TextChanged += (_, _) => { _discChosen &= _filling; LookSoon(); };
        _outputDrive.SelectedIndexChanged += (_, _) => LookSoon();
        _total.ValueChanged += (_, _) => LookSoon();
        _discNum.ValueChanged += (_, _) => { _discChosen |= !_filling; LookSoon(); };
        _lookup.Click += (_, _) => LookUp();
        _pickFolder.Click += (_, _) => PickFolder();

        _start.Click += (_, _) => StartRip();
        _cancel.Click += (_, _) => StopRun();
        _processQueue.Click += (_, _) => OpenProcessQueueWindow();

        _tips.SetToolTip(_format, "The audio format of the ripped files");
        _tips.SetToolTip(_defaultFormat, "Start new tabs with this format and quality. Music and audiobooks each have their own");
        _tips.SetToolTip(_quality, "Bitrate for MP3 / Opus / AAC; not used for lossless formats");
        _tips.SetToolTip(_coverArt, "Download the album cover and embed it in the files");
        _tips.SetToolTip(_lookup, "Search by title and artist. With both empty, the CD itself is looked up");
        _tips.SetToolTip(_pickFolder, "Save in a folder of your own");
        _tips.SetToolTip(_paranoia, "How hard cyanrip checks each read. Lower is faster on a clean disc");
        _tips.SetToolTip(_retries, "How many times a bad read is retried. 0 = cyanrip's default (10)");
        _tips.SetToolTip(_queue, "Add this album to ripaudio's queue instead of ripping now (Album name needed)");
        _tips.SetToolTip(_processQueue, "Rip every queued album. Opens in its own PowerShell window, because it asks for each disc");

        if (_script == null)
            AppendLog("The CD scripts could not be written to %LOCALAPPDATA%\\RipTools\\app-scripts, so CDs cannot be ripped.", MessageKind.Error);
        else
            AppendLog($"ripaudio: {_script}", MessageKind.Detail);
        _setup.Look();
        AppendLog("Rips with no questions: best MusicBrainz match; stops (never overwrites) if the album folder already exists; skips unreadable parts. Fill in the title, or press Look up..., to name it yourself.", MessageKind.Detail);
        LayoutOnce.Release(held);
        ResumeLayout(false);
        PerformLayout();
    }

    private sealed record OutputItem(string Letter, string? DiskLabel, string State)
    {
        public override string ToString() => NameDriveDialog.Names.Called(Letter, DiskLabel) + State;
    }

    private static OutputItem Describe(DriveInfo d)
    {
        var letter = d.Name.TrimEnd('\\');
        try
        {
            return d.IsReady ? new OutputItem(letter, d.VolumeLabel, $" - {d.AvailableFreeSpace / 1_000_000_000.0:0} GB free") : new OutputItem(letter, null, " - not ready");
        }
        catch (IOException) { return new OutputItem(letter, null, ""); }
    }

    private void DriveNamesChanged(object? sender, EventArgs e)
    {
        NameDriveDialog.Redraw(_drive);
        NameDriveDialog.Redraw(_outputDrive);
    }

    private void UpdateQuality()
    {
        var value = Formats[Math.Max(0, _format.SelectedIndex)].Value;
        _quality.Enabled = !IsRunning && new RipAudioOptions { Format = value }.HasLossy;
    }

    private string PickedFormat => RipAudioOptions.FormatKey(Formats[Math.Max(0, _format.SelectedIndex)].Value, PickedQuality);
    private int PickedQuality => _quality.SelectedIndex > 0 && new RipAudioOptions { Format = Formats[Math.Max(0, _format.SelectedIndex)].Value }.HasLossy
        ? int.Parse(((string)_quality.SelectedItem!).Split(' ')[0]) : 0;

    private string? SavedFormat => AppSettings.Load(AppSettings.DefaultPath) is var saved && IsBook ? saved.AudiobookFormat : saved.MusicFormat;

    private bool PickFormat(string? key)
    {
        if (key == null)
            return false;
        var (format, quality) = RipAudioOptions.ReadFormatKey(key);
        var index = Array.FindIndex(Formats, f => f.Value == format);
        if (index < 0)
            return false;
        _format.SelectedIndex = index;
        _quality.SelectedIndex = Math.Max(0, _quality.Items.IndexOf($"{quality} kbps"));
        return true;
    }

    private void ShowDefaultFormat() => _defaultFormat.Checked = SavedFormat == PickedFormat;

    private void ToggleDefaultFormat()
    {
        var key = _defaultFormat.Checked ? null : PickedFormat;
        var saved = AppSettings.Update(AppSettings.DefaultPath, s =>
        {
            if (IsBook)
                s.AudiobookFormat = key;
            else
                s.MusicFormat = key;
        });
        _statusLabel.Text = !saved ? "Defaults could not be saved" : key == null ? "No default format any more" : "Defaults saved";
        ShowDefaultFormat();
    }

    private void BuildLayout()
    {
        const AnchorStyles wide = AnchorStyles.Left | AnchorStyles.Right;
        var disc = _discCard = new Card("Music CD", () => FormSummary.Cd(_drive.SelectedItem is string d ? NameDriveDialog.Names.Called(d) : "", _album.Text, _artist.Text, DiscToRip, IsBook ? (int)_total.Value : 0));
        disc.AddField("CD drive", new Row((_drive, true), (_eject, false)));
        disc.Add(_contents);
        disc.SizeChanged += (_, _) => _contents.MaximumSize = new Size(Math.Max(100, disc.ClientSize.Width - LogicalToDeviceUnits(30)), 0);
        disc.AddField("What is on it", _kind);
        disc.Add(_albumCaption);
        disc.Add(new Row((_album, true), (_lookup, false))).Anchor = wide;
        disc.Add(_artistCaption);
        _artist.Anchor = wide;
        _artist.Margin = new Padding(0, 0, 0, 4);
        disc.Add(_artist);
        disc.Add(new Row((_discCaption, false), (_discNum, false), (_ofCaption, false), (_total, false)));

        var output = new Card("Save to", () => $"{_outputDrive.SelectedItem}, {Formats[Math.Max(0, _format.SelectedIndex)].Value.ToUpperInvariant().Replace(",", " + ")}");
        output.AddField("Drive or folder", new Row((_outputDrive, true), (_pickFolder, false)));
        output.Add(_place);
        output.Add(new Row((Card.Caption("Format and quality"), false), (_defaultFormat, false)));
        output.Add(new Row((_format, true), (_quality, false))).Anchor = wide;
        output.Add(_coverArt);

        var reading = new Card("Reading", () => string.Join(", ", new[] { _paranoia.SelectedIndex > 0 ? $"care {_paranoia.SelectedIndex - 1}" : "careful", _retries.Value > 0 ? $"{_retries.Value} retries" : "", _requireMb.Checked ? "MusicBrainz names only" : "", _queue.Checked ? "queue only" : "" }.Where(t => t.Length > 0)));
        reading.AddField("How carefully", _paranoia);
        reading.Add(new Row((Card.Caption("Retries (0 = default)"), false), (_retries, false))).Anchor = wide;
        foreach (var box in new[] { _requireMb, _ebay, _queue })
        {
            box.Margin = new Padding(0, 5, 0, 0);
            reading.Add(box);
        }

        var form = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, BackColor = Theme.Window };
        LayoutOnce.HoldBack(form);
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (var card in new[] { disc, output, reading })
        {
            card.Dock = DockStyle.Fill;
            form.Controls.Add(card);
        }
        var scroll = new ScrollArea(form);

        // Boxes the user closed stay closed, as in the other tabs
        var closed = AppSettings.Load(AppSettings.DefaultPath).ClosedCards ?? new();
        foreach (var (card, name) in new[] { (disc, "Music CD"), (output, "Music save to"), (reading, "Music reading") })
        {
            card.Open = !closed.Contains(name);
            card.Toggled += (_, _) => AppSettings.Update(AppSettings.DefaultPath, s =>
                s.ClosedCards = (s.ClosedCards ?? new()).Where(n => n != name).Concat(card.Open ? Array.Empty<string>() : new[] { name }).ToList());
        }
        void Refresh(object? sender, EventArgs e)
        {
            foreach (var card in new[] { disc, output, reading })
                card.RefreshSummary();
        }
        foreach (var box in new[] { _album, _artist })
            box.TextChanged += Refresh;
        foreach (var list in new[] { _drive, _kind, _outputDrive, _format, _paranoia })
            list.SelectedIndexChanged += Refresh;
        foreach (var number in new[] { _discNum, _total, _retries })
            number.ValueChanged += Refresh;
        foreach (var tick in new[] { _requireMb, _queue })
            tick.CheckedChanged += Refresh;

        var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Margin = new Padding(0, 0, 12, 0), BackColor = Theme.Window };
        LayoutOnce.HoldBack(left);
        left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var kinds = new KindSwitch(music: true);
        kinds.OtherWanted += (_, _) => OtherKindWanted?.Invoke(this, EventArgs.Empty);
        left.Controls.Add(kinds);
        left.Controls.Add(scroll);
        left.Controls.Add(new Row((_start, true), (_cancel, false)) { Dock = DockStyle.Fill });
        _processQueue.Margin = new Padding(0, 4, 0, 0);
        left.Controls.Add(_processQueue);

        var body = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Padding = new Padding(12, 12, 12, 6), BackColor = Theme.Window };
        LayoutOnce.HoldBack(body);
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 440));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        body.Controls.Add(left, 0, 0);
        var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = Padding.Empty, BackColor = Theme.Window };
        LayoutOnce.HoldBack(right);
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        right.Controls.Add(_setup, 0, 0);
        right.Controls.Add(_finished, 0, 1);
        right.Controls.Add(_log, 0, 2);
        output.SizeChanged += (_, _) => _place.MaximumSize = new Size(Math.Max(100, output.ClientSize.Width - LogicalToDeviceUnits(30)), 0);
        right.SizeChanged += (_, _) =>
        {
            _setup.FitTo(right.ClientSize.Width - LogicalToDeviceUnits(32));
            _finished.FitTo(right.ClientSize.Width - LogicalToDeviceUnits(32));
        };
        _finished.OpenFolders += OpenFolder;
        _finished.ShowLog += log => LogRequested?.Invoke(this, log);
        body.Controls.Add(right, 1, 0);

        var status = new StatusStrip { BackColor = Theme.Window, SizingGrip = false, RenderMode = ToolStripRenderMode.System };
        _statusLabel.ForeColor = Theme.Muted;
        status.Items.Add(_statusLabel);
        Controls.Add(body);
        Controls.Add(status);
    }

    private readonly string? _givenOutput;
    private bool IsBook => _kind.SelectedIndex == 1;
    private string OutputPlace => (_outputDrive.SelectedItem as OutputItem)?.Letter ?? "C:";

    private RipAudioOptions ReadOptions() => new()
    {
        Drive = _drive.SelectedItem as string ?? "",
        OutputDrive = OutputLocation.DriveOf(OutputPlace),
        OutputFolder = OutputLocation.IsFolder(OutputPlace) ? OutputPlace : null,
        Audiobook = IsBook,
        TotalDiscs = IsBook ? (int)_total.Value : 0,
        Album = _album.Text.Trim(),
        Artist = _artist.Text.Trim(),
        Format = Formats[Math.Max(0, _format.SelectedIndex)].Value,
        Quality = PickedQuality,
        DiscNum = DiscToRip,
        ParanoiaLevel = _paranoia.SelectedIndex - 1,
        Retries = (int)_retries.Value,
        RequireMusicBrainz = _requireMb.Checked,
        CheckEbayPrice = _ebay.Checked,
        CoverArt = _coverArt.Checked,
        Queue = _queue.Checked && !IsBook
    };

    // An audiobook on one disc needs no "Disc 1" folder. Without a title the CD's own entry says
    // which disc it is, unless the user did.
    private int DiscToRip => !IsBook ? (int)_discNum.Value
        : _total.Value == 1 || (_album.Text.Trim().Length == 0 && !_discChosen) ? 0 : (int)_discNum.Value;

    private string TitleFolder => AudiobookSet.TitleFolder(OutputPlace, _artist.Text, _album.Text, IsBook);
    private string TargetFolder => DiscToRip > 0 ? $@"{TitleFolder}\Disc {DiscToRip}" : TitleFolder;

    private void ShowKind()
    {
        _albumCaption.Text = IsBook ? "Title" : "Album";
        _artistCaption.Text = IsBook ? "Author or publisher" : "Artist";
        _discCaption.Text = IsBook ? "Disc" : "Disc number in a set (0 = not a set)";
        _ofCaption.Visible = _total.Visible = IsBook;
        _tips.SetToolTip(_discNum, IsBook ? "This disc's number. It moves on by itself after each disc"
            : "For an album on several discs: this disc's number. Each disc gets its own folder, like Album\\Disc 2. 0 = an album on one disc");
        _tips.SetToolTip(_total, "How many discs the set has. 0 = not known");
        // Speech needs no lossless files
        if (!_formatChosen && !PickFormat(SavedFormat))
            _format.SelectedIndex = IsBook ? 1 : 0;
        ShowDefaultFormat();
        if (IsBook)
            _queue.Checked = false;
        _queue.Enabled = !IsBook && !IsRunning;
        _filling = true;
        _discNum.Value = IsBook ? 1 : 0;
        _filling = _discChosen = false;
        if (_guess != null && IsGuess)
            FillDiscNumber(_guess);

        var saved = AppSettings.Load(AppSettings.DefaultPath);
        if (!SelectOutput(IsBook ? saved.AudiobookOutput : saved.MusicOutput) && !SelectOutput(_givenOutput) && !SelectOutput(_config.DefaultOutputDrive) && _outputDrive.SelectedIndex < 0 && _outputDrive.Items.Count > 0)
            _outputDrive.SelectedIndex = 0;
        LookSoon();
    }

    /// <summary>Selects a drive or folder; false when its drive is not there.</summary>
    private bool SelectOutput(string? place)
    {
        if (string.IsNullOrWhiteSpace(place))
            return false;
        place = OutputLocation.Normalize(place);
        var items = _outputDrive.Items.Cast<OutputItem>().ToList();
        if (items.Find(i => i.Letter.Equals(OutputLocation.DriveOf(place), StringComparison.OrdinalIgnoreCase)) is not { } drive)
            return false;
        var item = items.Find(i => i.Letter.Equals(place, StringComparison.OrdinalIgnoreCase));
        if (item == null)
            _outputDrive.Items.Insert(0, item = new OutputItem(place, null, drive.State));
        _outputDrive.SelectedItem = item;
        return true;
    }

    private void PickFolder()
    {
        using var dialog = new FolderBrowserDialog
        {
            Description = IsBook ? "Choose the folder to save audiobooks in" : "Choose the folder to save music in",
            UseDescriptionForTitle = true, InitialDirectory = OutputPlace + "\\"
        };
        if (dialog.ShowDialog(this) == DialogResult.OK && (dialog.SelectedPath.StartsWith(@"\\", StringComparison.Ordinal) || !SelectOutput(dialog.SelectedPath)))
            MessageBox.Show(this, "RipDisc needs a folder on a drive with a letter. Give the network folder a drive letter in Windows first (Map network drive).",
                "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void LookSoon()
    {
        _lookSoon.Stop();
        _lookSoon.Start();
    }

    /// <summary>Says where this disc goes and which are there, and moves on to the first one missing.</summary>
    private async Task ShowPlaceAsync()
    {
        if (IsDisposed || IsRunning)
            return;
        if (_album.Text.Trim().Length == 0)
        {
            _place.Text = $"Saves in {AudiobookSet.Library(OutputPlace, IsBook)}";
            return;
        }
        var there = "";
        if (IsBook || DiscToRip > 0)
        {
            var folder = TitleFolder;
            var have = await Task.Run(() => AudiobookSet.Discs(folder)); // a sleeping disk takes a while
            if (IsDisposed || IsRunning || folder != TitleFolder)
                return;
            there = AudiobookSet.Describe(have, IsBook ? (int)_total.Value : 0);
            // Another tab's disc is as good as there
            var others = _claims.SavingInto(folder).Select(f => System.Text.RegularExpressions.Regex.Match(f, @"\\Disc (\d+)$")).Where(m => m.Success).Select(m => int.Parse(m.Groups[1].Value));
            if (IsBook && !_discChosen && AudiobookSet.Next(have.Concat(others).ToHashSet(), (int)_total.Value) is { } next && next != _discNum.Value)
            {
                _filling = true;
                _discNum.Value = next;
                _filling = false;
            }
        }
        _place.Text = $"Saves in {TargetFolder}{(there.Length > 0 ? Environment.NewLine + there : "")}";
    }

    private void LookUp()
    {
        using var dialog = new MusicLookupDialog(_album.Text.Trim(), _artist.Text.Trim(), IsBook, new MusicLookup(), ReadDiscAsync);
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;
        (_album.Text, _artist.Text) = (dialog.PickedTitle, dialog.PickedArtist);
        if (dialog.Picked is not { Discs: > 1 } set)
            return;
        // Editions differ: a number the user typed stays
        if (IsBook && _total.Value == 0)
            _total.Value = Math.Min(set.Discs, 99);
        // The CD said which one of the set it is
        if (set.Disc is > 0 and <= 99)
        {
            _discNum.Value = set.Disc;
            _discChosen = true;
        }
    }

    // Never from a drive a rip is using: that can spoil it
    private async Task<(CdToc? Toc, string? Problem)> ReadDiscAsync()
    {
        if (_drive.SelectedItem is not string drive)
            return (null, "No CD drive is picked.");
        var busy = await DrivesBusy.FindAsync(_claims, this, _config.LogDirectory);
        if (busy.Drives.Contains(drive, StringComparer.OrdinalIgnoreCase))
            return (null, $"{drive} is busy with a rip, so its CD was not looked at.");
        if (busy.UnknownMakeMkvRips > 0)
            return (null, $"MakeMKV is ripping from a drive that could not be told, so {drive} was not looked at.");
        var reading = Task.Run(() => ReadToc(drive));
        if (await Task.WhenAny(reading, Task.Delay(TimeSpan.FromSeconds(20))) != reading)
            return (null, $"{drive} did not answer.");
        return reading.Result is { } toc ? (toc, null) : (null, $"There is no music CD in {drive}.");
    }

    private void StartRip()
    {
        if (IsRunning)
            return;
        if (_script == null)
        {
            MessageBox.Show(this, "The CD scripts could not be written. See the message in this tab.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var options = ReadOptions();
        var tools = _setup.Look();
        if (!options.Queue && tools.CyanRip == null)
        {
            MessageBox.Show(this, "cyanrip, which reads the CD, is not installed yet. Press Install in the box at the top right.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (options.Queue && options.Album.Length == 0)
        {
            _discCard.Open = true;
            MessageBox.Show(this, "Queue only needs the Album name.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            _album.Focus();
            return;
        }
        if (!options.Queue && options.Drive.Length == 0)
        {
            _discCard.Open = true;
            MessageBox.Show(this, "Pick the CD drive.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (!options.Queue)
        {
            var target = options.Album.Length > 0 ? TargetFolder : null;
            // The discs of a music set share a folder
            var clash = _claims.TryClaimRip(this, options.Drive, target == null ? $"music CD in {options.Drive}" : $"{options.Album}{(options.DiscNum > 0 ? $", disc {options.DiscNum}" : "")}",
                TabName, target == null ? null : $"{target}|{options.DiscNum}", target);
            if (clash != null)
            {
                MessageBox.Show(this, clash, "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        if (!options.Queue)
            options = options with { DiscInfo = DiscInfoFor(options.Drive) };
        var args = RipAudioLauncher.BuildUnattendedArguments(_script, options);
        var oem = Encoding.GetEncoding(System.Globalization.CultureInfo.CurrentCulture.TextInfo.OEMCodePage);
        var psi = new ProcessStartInfo("powershell.exe", args)
        {
            UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = Path.GetDirectoryName(_script)!,
            RedirectStandardOutput = true, RedirectStandardError = true, RedirectStandardInput = true,
            StandardOutputEncoding = oem, StandardErrorEncoding = oem
        };
        // Programs installed since this app was started are not on its own PATH
        psi.Environment["PATH"] = tools.PathFor(Environment.GetEnvironmentVariable("PATH") ?? "");
        psi.Environment.Remove("PSModulePath"); // PowerShell 7's breaks Windows PowerShell's
        _log.Clear(); // the last rip is still under Logs
        AppendLog($"> rip-audio.ps1 {args[(args.IndexOf(".ps1\"", StringComparison.Ordinal) + 6)..]}", MessageKind.Header);
        try
        {
            var process = new Process { StartInfo = psi, EnableRaisingEvents = true };
            process.OutputDataReceived += (_, e) => { if (e.Data != null) BeginInvokeSafe(() => OnOutput(e.Data, false)); };
            process.ErrorDataReceived += (_, e) => { if (e.Data != null) BeginInvokeSafe(() => OnOutput(e.Data, true)); };
            process.Exited += (_, _) => BeginInvokeSafe(OnExited);
            process.Start();
            process.StandardInput.Close(); // nobody types here: end of input = each prompt's safe default
            process.BeginOutputReadLine();
            process.BeginErrorReadLine();
            _process = process;
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            _claims.Release(this);
            AppendLog($"Could not start ripaudio: {ex.Message}", MessageKind.Error);
            return;
        }
        _stopping = Failed = false;
        Progress = null;
        LogLocation = null;
        _outcome = new MusicOutcome();
        _started = Environment.TickCount64;
        _queueing = options.Queue;
        _ripping = options;
        AppSettings.Update(AppSettings.DefaultPath, s =>
        {
            if (options.Audiobook)
                s.AudiobookOutput = OutputPlace;
            else
                s.MusicOutput = OutputPlace;
        });
        _finished.Visible = false;
        _ripDrive = options.Queue ? "" : options.Drive;
        SetCaption($"\u266A {(options.Queue ? "queue" : AlbumOrMusic)} ripping");
        _statusLabel.Text = options.Queue ? "Adding to the queue..." : $"Ripping the CD in {options.Drive}...";
        SetRunning(true);
    }

    private void OnOutput(string line, bool error)
    {
        // Countdowns and progress redraw one line with \r: keep the last state only
        var text = line.Split('\r').LastOrDefault(s => s.Trim().Length > 0) ?? "";
        if (text.Length == 0)
            return;
        var colour = error || text.Contains("ERROR", StringComparison.Ordinal) || text.StartsWith("STOPPED", StringComparison.Ordinal) ? MessageKind.Error
            : text.Contains("WARNING", StringComparison.Ordinal) ? MessageKind.Warning
            : text.TrimStart().StartsWith("[STEP", StringComparison.Ordinal) || text.Contains("COMPLETE", StringComparison.Ordinal) ? MessageKind.Success
            : text.Contains("(answered automatically)", StringComparison.Ordinal) ? MessageKind.Detail
            : MessageKind.Info;
        AppendLog(text, colour);
        _outcome.Read(text);
        if (System.Text.RegularExpressions.Regex.Match(text, @"(?i)log file:\s*([a-z]:\\.+\.log)") is { Success: true } log)
            LogLocation = log.Groups[1].Value;
        if (text.TrimStart().StartsWith("[STEP", StringComparison.Ordinal))
            _statusLabel.Text = text.Trim();
        var track = System.Text.RegularExpressions.Regex.Match(text, @"(?i)track\s+(\d+)\s*(?:/|of)\s*(\d+)");
        if (track.Success)
        {
            _statusLabel.Text = $"Ripping track {track.Groups[1].Value} of {track.Groups[2].Value}";
            // The tracks before this one are done
            if (int.TryParse(track.Groups[1].Value, out var number) && int.TryParse(track.Groups[2].Value, out var of) && number >= 1 && number <= of)
                Progress = Math.Max(Progress ?? 0, (number - 1) * 100.0 / of);
            CaptionChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    private void OnExited()
    {
        var process = _process;
        if (process == null)
            return;
        // Let the last output lines arrive before the exit is reported
        process.WaitForExit();
        var code = process.ExitCode;
        process.Dispose();
        _process = null;
        _claims.Release(this);
        var (mark, text, colour) = _stopping ? ("\u25A0", "Stopped.", MessageKind.Warning)
            : code == 0 ? ("\u2713", "Done.", MessageKind.Success)
            : _outcome.Stopped is { } why ? ("\u2717", $"Nothing was ripped: {why}", MessageKind.Error)
            : code == 3 ? ("\u2717", "Stopped: ripaudio needed an answer it could not guess (see above).", MessageKind.Error)
            : ("\u2717", $"ripaudio ended with an error (exit code {code}). See above.", MessageKind.Error);
        AppendLog(text, colour);
        Progress = null;
        Failed = !_stopping && (code != 0 || _outcome.Stopped != null);
        var next = !_stopping && !Failed && _ripping.Audiobook ? NextDisc() : null;
        if (next != null)
        {
            AppendLog(next, MessageKind.Success);
            text = next;
        }
        if (!_stopping && !_queueing)
            _finished.Show(Failed ? new RipSummary { Problem = text } : _outcome.Summary, CdName, TimeSpan.FromMilliseconds(Environment.TickCount64 - _started),
                Failed, _outcome.Folder is { } made ? new[] { made } : Array.Empty<string>(), LogLocation, next);
        _statusLabel.Text = text;
        SetCaption($"{mark} \u266A {AlbumOrMusic}");
        SetRunning(false);
        if (!_stopping)
            AttentionNeeded?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>Fills in the disc after this one, and says so. Null for a book on one disc.</summary>
    private string? NextDisc()
    {
        // The CD gave the names itself: the next disc has to go beside it
        if (_album.Text.Trim().Length == 0 && _outcome.Folder is { } made && AudiobookSet.FromFolder(made, AudiobookSet.Library(OutputPlace, audiobook: true)) is { } found)
            (_album.Text, _artist.Text) = found;
        _guess = null; // the rest of the set has this title too, known or not
        if (_ripping.DiscNum == 0)
            return null;
        var total = (int)_total.Value;
        var have = AudiobookSet.Discs(TitleFolder);
        have.Add(_ripping.DiscNum);
        _discChosen = false;
        if (AudiobookSet.Next(have, total) is not { } next)
            return total > 0 ? $"All {total} discs are there." : null;
        _filling = true;
        _discNum.Value = next;
        _filling = false;
        return $"Put in disc {next}{(total > 0 ? $" of {total}" : "")}, then press Rip CD.";
    }

    public void StopRun()
    {
        if (_process is not { } p)
            return;
        _stopping = true;
        AppendLog("Stopping ripaudio and cyanrip...", MessageKind.Warning);
        try { p.Kill(entireProcessTree: true); }
        catch (InvalidOperationException) { }
        catch (System.ComponentModel.Win32Exception ex) { AppendLog($"Could not stop it: {ex.Message}", MessageKind.Error); }
    }

    // Without a typed album, the folder ripaudio made has the name it found
    private string CdName => _album.Text.Trim() is { Length: > 0 } album ? album + (_ripping.DiscNum > 0 ? $", disc {_ripping.DiscNum}" : "")
        : Path.GetFileName(_outcome.Folder?.TrimEnd('\\')) is { Length: > 0 } found ? found : "The music CD";

    private void OpenFolder(string folder)
    {
        try { using var _ = Process.Start(new ProcessStartInfo("explorer.exe", $"\"{folder}\"") { UseShellExecute = true }); }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException) { AppendLog($"Could not open {folder}: {ex.Message}", MessageKind.Error); }
    }

    private void OpenProcessQueueWindow()
    {
        if (_script == null)
            return;
        try
        {
            Process.Start(new ProcessStartInfo("powershell.exe", $"-NoProfile -NoExit -ExecutionPolicy Bypass -File \"{_script}\" -ProcessQueue")
            {
                UseShellExecute = true, WorkingDirectory = Path.GetDirectoryName(_script)!
            });
            AppendLog("Opened ripaudio's queue in its own PowerShell window (it asks for each disc).", MessageKind.Success);
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            AppendLog($"Could not start ripaudio: {ex.Message}", MessageKind.Error);
        }
    }

    // Music tabs read no drives on their own (a label read can disturb a rip); nothing to refresh
    public Task RefreshOpticalDrivesAsync() => ShowContentsAsync();

    /// <summary>Says what is on the CD before it is ripped. Reads only its list of tracks, and not from a drive that rips.</summary>
    private async Task ShowContentsAsync()
    {
        if (IsRunning || IsDisposed || !IsHandleCreated)
            return; // a running rip keeps what it said
        var asked = ++_contentsAsked;
        bool Stale() => IsDisposed || IsRunning || asked != _contentsAsked;
        _cd = null;
        var from = _drive.SelectedItem as string ?? "";
        var (toc, problem) = await ReadDiscAsync();
        if (Stale())
            return;
        _cd = toc == null ? null : (from, toc.DiscId);
        if (toc == null)
        {
            _contents.Text = problem; // the names stay: the CD may just have been ripped and ejected
            return;
        }
        // Another CD: the last one's names do not fit it
        if (toc.DiscId != _guessedDisc)
            FillGuess(null);
        var length = VideoLengths.Text(toc.Length);
        if (!KnownDiscs.TryGetValue(toc.DiscId, out var found))
        {
            _contents.Text = MusicMatch.Contents(toc.Tracks, length, null) + ". Asking for the names...";
            var search = await new MusicLookup().ByDiscAsync(toc);
            found = search.Found;
            if (search.Unreachable.Count == 0)
                KnownDiscs[toc.DiscId] = found;
            if (Stale())
                return;
            if (found.Count == 0)
            {
                _contents.Text = MusicMatch.Contents(toc.Tracks, length, null) + (search.Unreachable.Count == 0 ? ". Its names are not known at MusicBrainz." : ". MusicBrainz did not answer, so no names.");
                return;
            }
        }
        var match = BestMatch(found);
        _contents.Text = MusicMatch.Contents(toc.Tracks, length, match) + (match == null ? ". Its names are not known at MusicBrainz." : "");
        // Once for each CD: a box the user empties stays empty
        if (toc.DiscId != _guessedDisc && !_queue.Checked)
        {
            _guessedDisc = toc.DiscId;
            FillGuess(MusicGuess.From(found));
        }
    }
    private MusicMatch? BestMatch(IReadOnlyList<MusicMatch> found) =>
        found.FirstOrDefault(m => m.Title.Equals(_album.Text.Trim(), StringComparison.OrdinalIgnoreCase)) ?? found.FirstOrDefault();

    private string DiscInfoFor(string drive) => _cd is { } cd && cd.Drive == drive
        ? DiscInfoFile.Write(DiscInfoFile.DefaultFolder, drive, cd.DiscId, KnownDiscs.TryGetValue(cd.DiscId, out var found) ? BestMatch(found) : null) ?? "" : "";

    private bool IsGuess => _album.Text == (_guess?.Title ?? "") && _artist.Text == (_guess?.Artist ?? "");

    // Null empties what the last CD filled in
    private void FillGuess(MusicGuess? guess)
    {
        if (!IsGuess)
        {
            // The user typed this album: only its disc number is news
            if (guess != null && _album.Text.Trim().Equals(guess.Title, StringComparison.OrdinalIgnoreCase))
                FillDiscNumber(guess);
            return;
        }
        var had = _guess;
        _guess = guess;
        _filling = true;
        (_album.Text, _artist.Text) = (guess?.Title ?? "", guess?.Artist ?? "");
        _filling = false;
        if (guess != null)
            FillDiscNumber(guess);
        else if (had is { Disc: > 0 })
        {
            _filling = true;
            _discNum.Value = IsBook ? 1 : 0;
            if (_total.Value == had.Discs)
                _total.Value = 0;
            _filling = _discChosen = false;
        }
    }

    private void FillDiscNumber(MusicGuess guess)
    {
        if (guess.Disc is 0 or > 99 || _discChosen)
            return;
        _filling = true;
        _discNum.Value = guess.Disc;
        if (IsBook && _total.Value == 0)
            _total.Value = Math.Min(guess.Discs, 99);
        _filling = false;
        _discChosen = true; // the CD said so: not the next one in the folder
    }

    public void DiscInserted(IReadOnlyCollection<string> drives, bool inFront) { }
    // The tool paths in Settings are not used here
    public string? LogLocation { get; private set; }
    public void ReloadConfig() { }

    /// <summary>Help shows where Cancel is; it never stops a rip itself.</summary>
    internal void ShowCancel()
    {
        Control button = IsRunning ? _cancel : _start;
        button.Focus();
        HintBubble.Show(button, IsRunning ? "Click to stop this rip" : "No rip is running in this tab", this);
    }

    private void SetRunning(bool running)
    {
        _start.Enabled = !running;
        _cancel.Enabled = running;
        foreach (Control c in new Control[] { _outputDrive, _format, _coverArt, _album, _artist, _discNum, _paranoia, _retries, _requireMb, _ebay, _processQueue, _kind, _total, _lookup, _pickFolder })
            c.Enabled = !running;
        _queue.Enabled = !running && !IsBook;
        LookSoon();
        _drive.Enabled = !running && !_queue.Checked;
        UpdateQuality();
        RunningChanged?.Invoke(this, EventArgs.Empty);
    }

    private void SetCaption(string caption)
    {
        _caption = caption;
        CaptionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void AppendLog(string message, MessageKind kind = MessageKind.Info) => _log.Append(message, kind);

    private void BeginInvokeSafe(Action action)
    {
        if (IsDisposed || !IsHandleCreated)
            return;
        try { BeginInvoke(action); }
        catch (InvalidOperationException) { }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && _process != null)
            StopRun();
        if (disposing)
            _lookSoon.Dispose();
        base.Dispose(disposing);
    }
}
