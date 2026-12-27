using System.Diagnostics;
using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>Where the tools and the temporary folder are; saved to ripdisc-config.json.</summary>
internal sealed class SettingsDialog : ThemedForm
{
    public const string MakeMkvPage = "https://www.makemkv.com/download/";
    public const string HandBrakePage = "https://handbrake.fr/downloads2.php";

    private readonly RipConfig _config = RipConfig.Load();
    private readonly TextBox _makeMkv = new();
    private readonly TextBox _handBrake = new();
    private readonly TextBox _ffmpeg = new();
    private readonly TextBox _temp = new();
    private readonly Label _problem = new() { AutoSize = true, ForeColor = Theme.Bad, Margin = new Padding(0, 6, 0, 0) };

    public SettingsDialog()
    {
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "RipDisc settings";
        Font = Theme.Body;
        BackColor = Theme.Window;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = MaximizeBox = ShowInTaskbar = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(14);

        _makeMkv.Text = _config.MakeMkvPath;
        _handBrake.Text = _config.HandBrakePath;
        _ffmpeg.Text = _config.FfmpegPath;
        _temp.Text = _config.TempRoot;

        var card = new Card("Tools and folders") { MinimumSize = new Size(600, 0) };
        card.AddField("MakeMKV (makemkvcon64.exe) - reads the disc", FileRow(_makeMkv, "makemkvcon|makemkvcon*.exe", MakeMkvPage));
        card.AddField("HandBrakeCLI.exe - makes the MP4 files (the command line version)", FileRow(_handBrake, "HandBrakeCLI|HandBrakeCLI.exe", HandBrakePage));
        card.AddField("ffmpeg.exe - optional, saves a Blu-ray's subtitles", FileRow(_ffmpeg, "ffmpeg|ffmpeg.exe", null));
        var browse = new FlatButton { Text = "Browse..." };
        browse.Click += (_, _) =>
        {
            using var dialog = new FolderBrowserDialog { SelectedPath = _temp.Text };
            if (dialog.ShowDialog(this) == DialogResult.OK)
                _temp.Text = dialog.SelectedPath;
        };
        card.AddField("Temporary folder - needs up to 50 GB free for a Blu-ray", new Row((_temp, true), (browse, false)));
        card.Add(_problem);

        var save = new FlatButton { Text = "Save", Primary = true, MinimumSize = new Size(90, 30) };
        var cancel = new FlatButton { Text = "Cancel", DialogResult = DialogResult.Cancel, MinimumSize = new Size(90, 30) };
        save.Click += (_, _) => Save();
        var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, Margin = Padding.Empty };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(save);

        var grid = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Location = new Point(14, 14) };
        grid.Controls.Add(card);
        grid.Controls.Add(buttons);
        Controls.Add(grid);
        AcceptButton = save;
        CancelButton = cancel;
        ResumeLayout(false);
        PerformLayout();
    }

    private Row FileRow(TextBox box, string filter, string? downloadPage)
    {
        var browse = new FlatButton { Text = "Browse..." };
        browse.Click += (_, _) =>
        {
            using var dialog = new OpenFileDialog { Filter = filter + "|Programs|*.exe" };
            if (File.Exists(box.Text))
                dialog.InitialDirectory = Path.GetDirectoryName(box.Text);
            if (dialog.ShowDialog(this) == DialogResult.OK)
                box.Text = dialog.FileName;
        };
        if (downloadPage == null)
            return new Row((box, true), (browse, false));
        var get = new FlatButton { Text = "Download page" };
        get.Click += (_, _) => OpenPage(this, downloadPage);
        return new Row((box, true), (browse, false), (get, false));
    }

    public static void OpenPage(IWin32Window owner, string url)
    {
        try { using var _ = Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            MessageBox.Show(owner, $"Open this page in your browser:\n\n{url}", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private void Save()
    {
        string Path_(TextBox box) => box.Text.Trim().Trim('"');
        var missing = new[] { _makeMkv, _handBrake, _ffmpeg }.Select(Path_).FirstOrDefault(p => p.Length > 0 && !File.Exists(p));
        if (missing != null)
        {
            _problem.Text = $"There is no file at {missing}";
            return;
        }
        var temp = Path_(_temp);
        if (!Path.IsPathFullyQualified(temp))
        {
            _problem.Text = "Give the temporary folder's full path, like C:\\Video";
            return;
        }
        var ffprobe = Path_(_ffmpeg).Length > 0 ? Path.Combine(Path.GetDirectoryName(Path_(_ffmpeg))!, "ffprobe.exe") : "";
        var changes = new List<(string, string)>();
        // Only what changed: a path found automatically stays automatic
        void Changed(string key, string value, string before) { if (value != before) changes.Add((key, value)); }
        Changed("makemkvPath", Path_(_makeMkv), _config.MakeMkvPath);
        Changed("handbrakePath", Path_(_handBrake), _config.HandBrakePath);
        Changed("ffmpegPath", Path_(_ffmpeg), _config.FfmpegPath);
        if (Path_(_ffmpeg) != _config.FfmpegPath && File.Exists(ffprobe))
            Changed("ffprobePath", ffprobe, _config.FfprobePath);
        Changed("tempRoot", temp, _config.TempRoot);
        if (changes.Count > 0 && !_config.SaveSettings(changes.ToArray()))
        {
            _problem.Text = $"Could not save {_config.SourcePath ?? RipConfig.UserConfigPath}";
            return;
        }
        DialogResult = DialogResult.OK;
        Close();
    }
}
