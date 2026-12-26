using System.Diagnostics;
using System.Text;
using RipDisc.Core;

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
    private readonly Button _start = new() { Text = "Rip CD", AutoSize = true, MinimumSize = new Size(110, 32) };
    private readonly Button _cancel = new() { Text = "Cancel", AutoSize = true, MinimumSize = new Size(110, 32), Enabled = false };
    private readonly Button _processQueue = new() { Text = "Process queue", AutoSize = true, MinimumSize = new Size(110, 32) };
    private readonly ToolTip _tips = new();
    private readonly RichTextBox _log = new()
    {
        Dock = DockStyle.Fill, ReadOnly = true, BackColor = Color.FromArgb(24, 24, 24),
        ForeColor = Color.Gainsboro, Font = new Font("Consolas", 11f), WordWrap = true, BorderStyle = BorderStyle.None
    };
    private readonly ToolStripStatusLabel _statusLabel = new() { Text = "Ready", Spring = true, TextAlign = ContentAlignment.MiddleLeft };

    private Process? _process;
    private bool _stopping;
    private string _caption = "\u266A Music";

    public event EventHandler? CaptionChanged;
    public event EventHandler? RunningChanged;
    public event EventHandler? AttentionNeeded;
    // A CD is read until the very end, so its drive is only free when the run is over
    public event EventHandler? DriveFreed { add { } remove { } }

    public string TabName { get; set; } = "a Music tab";
    public bool IsRunning => _process != null;
    public Button StartButton => _start;
    public string Caption => _caption;
    public string Status => _statusLabel.Text ?? "";

    public AudioSessionControl(RunClaims claims, IReadOnlyList<string> musicDrives, string? drive, string? outputDrive)
    {
        _claims = claims;
        _config = RipConfig.Load();
        _script = RipAudioLauncher.FindScript(_config.RipAudioPath, AppContext.BaseDirectory, _config.SourcePath);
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
            _outputDrive.Items.Add(new OutputItem(d.Name.TrimEnd('\\'), Describe(d)));
        var wanted = outputDrive ?? _config.DefaultOutputDrive;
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
            AppendLog("ripaudio was not found. Put the ripaudio folder beside ripdisc, or set ripAudioPath in ripdisc-config.json.", Color.Tomato);
        else if (!RipAudioLauncher.SupportsUnattended(_script))
            AppendLog($"This copy of ripaudio is too old for Music tabs (no -Unattended): {_script}. Update ripaudio.", Color.Tomato);
        else
            AppendLog($"ripaudio: {_script}", Color.Gray);
        AppendLog("Rips with no questions: best MusicBrainz match; stops (never overwrites) if the album folder already exists; skips unreadable parts. Fill in Album to name it yourself.", Color.Gray);
    }

    private sealed record OutputItem(string Letter, string Display)
    {
        public override string ToString() => Display;
    }

    private static string Describe(DriveInfo d)
    {
        try
        {
            return d.IsReady ? $"{d.Name.TrimEnd('\\')} {d.VolumeLabel} ({d.AvailableFreeSpace / 1_000_000_000.0:0} GB free)".Replace("  ", " ") : $"{d.Name.TrimEnd('\\')} (not ready)";
        }
        catch (IOException) { return d.Name.TrimEnd('\\'); }
    }

    private void UpdateQuality()
    {
        var value = Formats[Math.Max(0, _format.SelectedIndex)].Value;
        _quality.Enabled = !IsRunning && new RipAudioOptions { Format = value }.HasLossy;
    }

    private void BuildLayout()
    {
        var fields = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Padding = new Padding(10, 10, 10, 4) };
        void AddRow(string label, Control control)
        {
            fields.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 10, 3) });
            fields.Controls.Add(control);
        }
        static FlowLayoutPanel Flow(params Control[] controls)
        {
            var panel = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            panel.Controls.AddRange(controls);
            return panel;
        }
        Label Small(string text) => new() { Text = text, AutoSize = true, Margin = new Padding(16, 7, 3, 0) };

        var heading = new Label
        {
            Text = "\u266A Music CD (ripaudio)", AutoSize = true, Font = new Font(Font.FontFamily, 13f, FontStyle.Bold),
            ForeColor = Color.DarkMagenta, Margin = new Padding(3, 0, 3, 6)
        };
        fields.Controls.Add(heading);
        fields.SetColumnSpan(heading, 2);
        AddRow("CD drive:", _drive);
        AddRow("Output drive:", _outputDrive);
        AddRow("Format:", Flow(_format, Small("Quality:"), _quality));
        AddRow("", _coverArt);
        AddRow("Album:", _album);
        AddRow("Artist:", _artist);
        AddRow("Disc of a set:", Flow(_discNum, Small("(0 = its own folder)")));
        AddRow("Careful reading:", Flow(_paranoia, Small("Retries:"), _retries, Small("(0 = default)")));
        AddRow("", Flow(_requireMb, _ebay, _queue));

        var buttons = Flow(_start, _cancel, _processQueue);
        buttons.Dock = DockStyle.Top;
        buttons.Padding = new Padding(10, 0, 10, 8);
        var logPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 0, 10, 0) };
        logPanel.Controls.Add(_log);
        var status = new StatusStrip();
        status.Items.Add(_statusLabel);

        Controls.Add(logPanel);
        Controls.Add(buttons);
        Controls.Add(fields);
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
        if (_script == null || !RipAudioLauncher.SupportsUnattended(_script))
        {
            MessageBox.Show(this, "ripaudio was not found, or is too old for Music tabs. See the message in this tab.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var options = ReadOptions();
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
        AppendLog("");
        AppendLog($"> rip-audio.ps1 {args[(args.IndexOf(".ps1\"", StringComparison.Ordinal) + 6)..]}", Color.DeepSkyBlue);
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
            AppendLog($"Could not start ripaudio: {ex.Message}", Color.Tomato);
            return;
        }
        _stopping = false;
        SetCaption($"\u266A {(options.Queue ? "queue" : options.Drive)} ripping");
        _statusLabel.Text = options.Queue ? "Adding to the queue..." : $"Ripping the CD in {options.Drive}...";
        SetRunning(true);
    }

    private void OnOutput(string line, bool error)
    {
        // Countdowns and progress redraw one line with \r: keep the last state only
        var text = line.Split('\r').LastOrDefault(s => s.Trim().Length > 0) ?? "";
        if (text.Length == 0)
            return;
        var colour = error || text.Contains("ERROR", StringComparison.Ordinal) || text.StartsWith("STOPPED", StringComparison.Ordinal) ? Color.Tomato
            : text.Contains("WARNING", StringComparison.Ordinal) ? Color.Gold
            : text.TrimStart().StartsWith("[STEP", StringComparison.Ordinal) || text.Contains("COMPLETE", StringComparison.Ordinal) ? Color.LimeGreen
            : text.Contains("(answered automatically)", StringComparison.Ordinal) ? Color.Gray
            : Color.Gainsboro;
        AppendLog(text, colour);
        if (text.TrimStart().StartsWith("[STEP", StringComparison.Ordinal))
            _statusLabel.Text = text.Trim();
        var track = System.Text.RegularExpressions.Regex.Match(text, @"(?i)track\s+(\d+)\s*(?:/|of)\s*(\d+)");
        if (track.Success)
            _statusLabel.Text = $"Ripping track {track.Groups[1].Value} of {track.Groups[2].Value}";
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
        var (mark, text, colour) = _stopping ? ("\u25A0", "Stopped.", Color.Gold)
            : code == 0 ? ("\u2713", "Done.", Color.LimeGreen)
            : code == 3 ? ("\u2717", "Stopped: ripaudio needed an answer it could not guess (see above).", Color.Tomato)
            : ("\u2717", $"ripaudio ended with an error (exit code {code}). See above.", Color.Tomato);
        AppendLog(text, colour);
        _statusLabel.Text = text;
        SetCaption($"{mark} \u266A {(_drive.SelectedItem as string ?? "")}");
        SetRunning(false);
        if (!_stopping)
            AttentionNeeded?.Invoke(this, EventArgs.Empty);
    }

    public void StopRun()
    {
        if (_process is not { } p)
            return;
        _stopping = true;
        AppendLog("Stopping ripaudio and cyanrip...", Color.Gold);
        try { p.Kill(entireProcessTree: true); }
        catch (InvalidOperationException) { }
        catch (System.ComponentModel.Win32Exception ex) { AppendLog($"Could not stop it: {ex.Message}", Color.Tomato); }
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
            AppendLog("Opened ripaudio's queue in its own PowerShell window (it asks for each disc).", Color.LimeGreen);
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            AppendLog($"Could not start ripaudio: {ex.Message}", Color.Tomato);
        }
    }

    // Music tabs read no drives on their own (a label read can disturb a rip); nothing to refresh
    public Task RefreshOpticalDrivesAsync() => Task.CompletedTask;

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

    private void AppendLog(string message, Color? colour = null)
    {
        if (_log.TextLength > 400_000)
        {
            _log.Select(0, _log.TextLength / 2);
            _log.SelectedText = "";
        }
        _log.SelectionStart = _log.TextLength;
        _log.SelectionLength = 0;
        _log.SelectionColor = colour ?? Color.Gainsboro;
        _log.AppendText(message + Environment.NewLine);
        _log.ScrollToCaret();
    }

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
