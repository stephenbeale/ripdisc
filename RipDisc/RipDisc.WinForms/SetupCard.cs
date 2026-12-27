using System.Diagnostics;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// Shown until MakeMKV and HandBrakeCLI are found: two numbered steps, each ticked off by itself
/// once its program is there.
/// </summary>
internal sealed class SetupCard : UserControl
{
    private readonly Label _makeMkv = Text_();
    private readonly Label _handBrake = Text_();
    private readonly FlatButton _getMakeMkv = new() { Text = "Download", Primary = true };
    private readonly FlatButton _install = new() { Text = "Install", Primary = true };
    private readonly FlatButton _page = new() { Text = "Download page" };
    private readonly Label _note = Text_();
    private readonly System.Windows.Forms.Timer _look = new() { Interval = 3000 };

    public event EventHandler? SettingsRequested;
    /// <summary>Time to look for the programs again.</summary>
    public event EventHandler? LookAgain;

    public SetupCard()
    {
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        BackColor = Theme.Window;
        var card = new Card("Before your first disc: two free downloads") { Dock = DockStyle.Top };
        card.Add(new Row((_makeMkv, true), (_getMakeMkv, false))).Anchor = AnchorStyles.Left | AnchorStyles.Right;
        card.Add(new Row((_handBrake, true), (_install, false), (_page, false))).Anchor = AnchorStyles.Left | AnchorStyles.Right;
        var settings = new FlatButton { Text = "I have them already..." };
        card.Add(new Row((_note, true), (settings, false))).Anchor = AnchorStyles.Left | AnchorStyles.Right;
        _note.ForeColor = Theme.Muted;
        _note.Text = "This box goes away by itself when both are found.";
        Controls.Add(card);

        _getMakeMkv.Click += (_, _) => SettingsDialog.OpenPage(this, SettingsDialog.MakeMkvPage);
        _page.Click += (_, _) => SettingsDialog.OpenPage(this, SettingsDialog.HandBrakePage);
        _install.Click += (_, _) => InstallHandBrake();
        settings.Click += (_, _) => SettingsRequested?.Invoke(this, EventArgs.Empty);
        _look.Tick += (_, _) => LookAgain?.Invoke(this, EventArgs.Empty);
        Disposed += (_, _) => _look.Dispose();
    }

    private static Label Text_() => new() { AutoSize = true, UseMnemonic = false, ForeColor = Theme.Ink };

    public void Show(bool hasMakeMkv, bool hasHandBrake)
    {
        _makeMkv.Text = hasMakeMkv ? "\u2713  MakeMKV is installed"
            : "1.  MakeMKV reads the disc. Install it, then open it once: that starts its free Blu-ray trial.";
        _makeMkv.ForeColor = hasMakeMkv ? Theme.Good : Theme.Ink;
        _getMakeMkv.Visible = !hasMakeMkv;
        _handBrake.Text = hasHandBrake ? "\u2713  HandBrakeCLI is installed" : "2.  HandBrakeCLI makes the MP4. Press Install and Windows fetches it.";
        _handBrake.ForeColor = hasHandBrake ? Theme.Good : Theme.Ink;
        _install.Visible = _page.Visible = !hasHandBrake;
        Visible = !(hasMakeMkv && hasHandBrake);
        _look.Enabled = Visible;
    }

    /// <summary>Lets the text wrap inside the room beside the buttons.</summary>
    public void FitTo(int width)
    {
        _makeMkv.MaximumSize = new Size(Math.Max(100, width - LogicalToDeviceUnits(110)), 0);
        _handBrake.MaximumSize = new Size(Math.Max(100, width - LogicalToDeviceUnits(210)), 0);
        _note.MaximumSize = new Size(Math.Max(100, width - LogicalToDeviceUnits(170)), 0);
    }

    // In its own window, so winget's progress and its questions are seen and answered by the user
    private void InstallHandBrake()
    {
        try
        {
            var process = Process.Start(new ProcessStartInfo("winget.exe", "install --id HandBrake.HandBrake.CLI --exact --source winget") { UseShellExecute = true });
            if (process == null)
                return;
            _install.Enabled = false;
            _install.Text = "Installing...";
            process.EnableRaisingEvents = true;
            process.Exited += (_, _) =>
            {
                try { BeginInvoke(() => Installed(process)); }
                catch (InvalidOperationException) { } // the tab was closed
            };
        }
        catch (System.ComponentModel.Win32Exception)
        {
            _note.Text = "Windows' installer (winget) is not on this PC. Download the command line version, unzip it, and put HandBrakeCLI.exe in the same folder as RipDisc.";
            SettingsDialog.OpenPage(this, SettingsDialog.HandBrakePage);
        }
    }

    private void Installed(Process process)
    {
        var worked = process.ExitCode == 0;
        process.Dispose();
        _install.Enabled = true;
        _install.Text = "Install";
        if (!worked)
            _note.Text = "HandBrakeCLI was not installed. Try again, or use Download page: unzip it and put HandBrakeCLI.exe in the same folder as RipDisc.";
        LookAgain?.Invoke(this, EventArgs.Empty);
    }
}
