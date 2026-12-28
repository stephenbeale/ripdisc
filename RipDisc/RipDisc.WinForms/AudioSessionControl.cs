using System.Diagnostics;
using System.Text;
using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// A Music tab: rips a music CD with ripaudio's rip-audio.ps1, run with no questions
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

    private readonly ComboBox _drive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly ComboBox _outputDrive = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    private readonly ComboBox _format = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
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
    private readonly ToolStripStatusLabel _statusLabel = new() { Text = "Ready", Spring = true, TextAlign = ContentAlignment.MiddleLeft };

    private Process? _process;
    private bool _stopping;
    private string _caption = "\u266A Music";

    public event EventHandler? CaptionChanged;
    public string CaptionDetail => "";
    private string AlbumOrDrive => _album.Text.Trim() is { Length: > 0 } album ? album : _drive.SelectedItem as string ?? "";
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
    public string Caption => _caption;
    public string Status => _statusLabel.Text ?? "";

    public AudioSessionControl(RunClaims claims, IReadOnlyList<string> musicDrives, string? drive, string? outputDrive)
    {
        _claims = claims;
        _config = RipConfig.Load();
        _script = RipAudioLauncher.ScriptToRun(_config.RipAudioPath, AppContext.BaseDirectory, _config.SourcePath);
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = Theme.Body;
        BackColor = Theme.Window;
        Dock = DockStyle.Fill;
        BuildLayout();

        foreach (var (label, _) in Formats)
            _format.Items.Add(label);
        _format.SelectedIndex = 0;
        _quality.Items.AddRange(new object[] { "Default", "128 kbps", "192 kbps", "256 kbps", "320 kbps" });
        _quality.SelectedIndex = 0;
        _paranoia.Items.AddRange(new object[] { "Default (3, most careful)", "0 - fastest", "1", "2", "3 - most careful" });
        _paranoia.SelectedIndex = 0;
        _format.SelectedIndexChanged += (_, _) => UpdateQuality();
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
        var wanted = OutputLocation.DriveOf(outputDrive ?? _config.DefaultOutputDrive);
        _outputDrive.SelectedItem = _outputDrive.Items.Cast<OutputItem>()
            .FirstOrDefault(i => i.Letter.Equals(wanted.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase)) ?? (_outputDrive.Items.Count > 0 ? _outputDrive.Items[0] : null);

        _start.Click += (_, _) => StartRip();
        _cancel.Click += (_, _) => StopRun();
        _processQueue.Click += (_, _) => OpenProcessQueueWindow();

        _tips.SetToolTip(_format, "The audio format of the ripped files");
        _tips.SetToolTip(_quality, "Bitrate for MP3 / Opus / AAC; not used for lossless formats");
        _tips.SetToolTip(_coverArt, "Download the album cover and embed it in the files");
        _tips.SetToolTip(_discNum, "For a set ripped into one shared folder: this disc's number (files become 2-01, 2-02...). 0 = this disc gets its own folder");
        _tips.SetToolTip(_paranoia, "How hard cyanrip checks each read. Lower is faster on a clean disc");
        _tips.SetToolTip(_retries, "How many times a bad read is retried. 0 = cyanrip's default (10)");
        _tips.SetToolTip(_queue, "Add this album to ripaudio's queue instead of ripping now (Album name needed)");
        _tips.SetToolTip(_processQueue, "Rip every queued album. Opens in its own PowerShell window, because it asks for each disc");

        if (_script == null)
            AppendLog("The CD scripts could not be written to %LOCALAPPDATA%\\RipTools\\app-scripts, so CDs cannot be ripped.", MessageKind.Error);
        else
            AppendLog($"ripaudio: {_script}", MessageKind.Detail);
        _setup.Look();
        AppendLog("Rips with no questions: best MusicBrainz match; stops (never overwrites) if the album folder already exists; skips unreadable parts. Fill in Album to name it yourself.", MessageKind.Detail);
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

    private void BuildLayout()
    {
        const AnchorStyles wide = AnchorStyles.Left | AnchorStyles.Right;
        var disc = new Card("Music CD");
        disc.AddField("CD drive", _drive);
        disc.AddField("Album", _album);
        disc.AddField("Artist", _artist);
        disc.Add(new Row((Card.Caption("Disc number in a set (0 = its own folder)"), false), (_discNum, false)));

        var output = new Card("Save to");
        output.AddField("Drive", _outputDrive);
        output.AddField("Format and quality", new Row((_format, true), (_quality, false)));
        output.Add(_coverArt);

        var reading = new Card("Reading");
        reading.AddField("How carefully", _paranoia);
        reading.Add(new Row((Card.Caption("Retries (0 = default)"), false), (_retries, false))).Anchor = wide;
        foreach (var box in new[] { _requireMb, _ebay, _queue })
        {
            box.Margin = new Padding(0, 5, 0, 0);
            reading.Add(box);
        }

        var form = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, BackColor = Theme.Window };
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (var card in new[] { disc, output, reading })
        {
            card.Dock = DockStyle.Fill;
            form.Controls.Add(card);
        }
        var scroll = new ScrollArea(form);

        var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = new Padding(0, 0, 12, 0), BackColor = Theme.Window };
        left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.Controls.Add(scroll);
        left.Controls.Add(new Row((_start, true), (_cancel, false)) { Dock = DockStyle.Fill });
        _processQueue.Margin = new Padding(0, 4, 0, 0);
        left.Controls.Add(_processQueue);

        var body = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Padding = new Padding(12, 12, 12, 6), BackColor = Theme.Window };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 440));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        body.Controls.Add(left, 0, 0);
        var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = Padding.Empty, BackColor = Theme.Window };
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        right.Controls.Add(_setup, 0, 0);
        right.Controls.Add(_finished, 0, 1);
        right.Controls.Add(_log, 0, 2);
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

    private RipAudioOptions ReadOptions() => new()
    {
        Drive = _drive.SelectedItem as string ?? "",
        OutputDrive = (_outputDrive.SelectedItem as OutputItem)?.Letter,
        Album = _album.Text.Trim(),
        Artist = _artist.Text.Trim(),
        Format = Formats[Math.Max(0, _format.SelectedIndex)].Value,
        Quality = _quality.Enabled && _quality.SelectedIndex > 0 ? int.Parse(((string)_quality.SelectedItem!).Split(' ')[0]) : 0,
        DiscNum = (int)_discNum.Value,
        ParanoiaLevel = _paranoia.SelectedIndex - 1,
        Retries = (int)_retries.Value,
        RequireMusicBrainz = _requireMb.Checked,
        CheckEbayPrice = _ebay.Checked,
        CoverArt = _coverArt.Checked,
        Queue = _queue.Checked
    };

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
            MessageBox.Show(this, "Queue only needs the Album name.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            _album.Focus();
            return;
        }
        if (!options.Queue && options.Drive.Length == 0)
        {
            MessageBox.Show(this, "Pick the CD drive.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (!options.Queue)
        {
            var clash = _claims.TryClaimRip(this, options.Drive, $"music CD in {options.Drive}", TabName);
            if (clash != null)
            {
                MessageBox.Show(this, clash, "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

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
        AppendLog("");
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
        _finished.Visible = false;
        SetCaption($"\u266A {(options.Queue ? "queue" : AlbumOrDrive)} ripping");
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
            : code == 3 ? ("\u2717", "Stopped: ripaudio needed an answer it could not guess (see above).", MessageKind.Error)
            : ("\u2717", $"ripaudio ended with an error (exit code {code}). See above.", MessageKind.Error);
        AppendLog(text, colour);
        Progress = null;
        Failed = !_stopping && code != 0;
        if (!_stopping && !_queueing)
            _finished.Show(Failed ? new RipSummary { Problem = text } : _outcome.Summary, CdName, TimeSpan.FromMilliseconds(Environment.TickCount64 - _started),
                Failed, _outcome.Folder is { } made ? new[] { made } : Array.Empty<string>(), LogLocation);
        _statusLabel.Text = text;
        SetCaption($"{mark} \u266A {AlbumOrDrive}");
        SetRunning(false);
        if (!_stopping)
            AttentionNeeded?.Invoke(this, EventArgs.Empty);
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
    private string CdName => _album.Text.Trim() is { Length: > 0 } album ? album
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
    public Task RefreshOpticalDrivesAsync() => Task.CompletedTask;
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
        foreach (Control c in new Control[] { _outputDrive, _format, _coverArt, _album, _artist, _discNum, _paranoia, _retries, _requireMb, _ebay, _queue, _processQueue })
            c.Enabled = !running;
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
        base.Dispose(disposing);
    }
}
