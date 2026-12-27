using System.Diagnostics;
using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>Shown in a Music tab until the two programs a CD needs are found. Windows' own installer fetches them.</summary>
internal sealed class MusicSetupCard : UserControl
{
    private readonly Label _cyanRip = Text_(), _flac = Text_(), _note = Text_();
    private readonly FlatButton _getCyanRip = new() { Text = "Install", Primary = true };
    private readonly FlatButton _getFlac = new() { Text = "Install", Primary = true };
    private readonly System.Windows.Forms.Timer _look = new() { Interval = 3000 };

    public MusicSetupCard()
    {
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(0, 0, 0, 12); // a gap above the log
        BackColor = Theme.Window;
        var card = new Card("Music CDs need two free programs") { Dock = DockStyle.Top };
        const AnchorStyles wide = AnchorStyles.Left | AnchorStyles.Right;
        card.Add(new Row((_cyanRip, true), (_getCyanRip, false))).Anchor = wide;
        card.Add(new Row((_flac, true), (_getFlac, false))).Anchor = wide;
        card.Add(_note);
        _note.ForeColor = Theme.Muted;
        _note.Text = "This box goes away by itself when both are found.";
        Controls.Add(card);
        _getCyanRip.Click += (_, _) => Install(_getCyanRip, MusicTools.CyanRipPackage, "https://github.com/cyanreg/cyanrip/releases");
        _getFlac.Click += (_, _) => Install(_getFlac, MusicTools.FlacPackage, "https://xiph.org/flac/download.html");
        _look.Tick += (_, _) => Look();
        Disposed += (_, _) => _look.Dispose();
    }

    /// <summary>Lets the text wrap inside the room beside the buttons.</summary>
    public void FitTo(int width)
    {
        _cyanRip.MaximumSize = _flac.MaximumSize = new Size(Math.Max(100, width - LogicalToDeviceUnits(110)), 0);
        _note.MaximumSize = new Size(Math.Max(100, width - LogicalToDeviceUnits(10)), 0);
    }

    private static Label Text_() => new() { AutoSize = true, UseMnemonic = false, ForeColor = Theme.Ink };

    /// <summary>What was found the last time it looked.</summary>
    public MusicTools Look()
    {
        var tools = MusicTools.Find();
        Show(tools);
        return tools;
    }

    internal void Show(MusicTools tools)
    {
        _cyanRip.Text = tools.CyanRip != null ? "\u2713  cyanrip is installed" : "1.  cyanrip reads the CD. Press Install and Windows fetches it.";
        _cyanRip.ForeColor = tools.CyanRip != null ? Theme.Good : Theme.Ink;
        _getCyanRip.Visible = tools.CyanRip == null;
        _flac.Text = tools.MetaFlac != null ? "\u2713  FLAC is installed" : "2.  FLAC puts the cover and the names in FLAC files. CDs rip without it.";
        _flac.ForeColor = tools.MetaFlac != null ? Theme.Good : Theme.Ink;
        _getFlac.Visible = tools.MetaFlac == null;
        Visible = tools.CyanRip == null || tools.MetaFlac == null;
        _look.Enabled = Visible;
    }

    // In its own window, so winget's progress and its questions are seen and answered by the user
    private void Install(FlatButton button, string package, string page)
    {
        try
        {
            var process = Process.Start(new ProcessStartInfo("winget.exe", $"install --id {package} --exact --source winget") { UseShellExecute = true });
            if (process == null)
                return;
            button.Enabled = false;
            button.Text = "Installing...";
            process.EnableRaisingEvents = true;
            process.Exited += (_, _) =>
            {
                try { BeginInvoke(() => Installed(process, button)); }
                catch (InvalidOperationException) { } // the tab was closed
            };
        }
        catch (System.ComponentModel.Win32Exception)
        {
            _note.Text = "Windows' installer (winget) is not on this PC. Install the program from the page that opened, so that it is on the PATH.";
            SettingsDialog.OpenPage(this, page);
        }
    }

    private void Installed(Process process, FlatButton button)
    {
        var worked = process.ExitCode == 0;
        process.Dispose();
        button.Enabled = true;
        button.Text = "Install";
        if (!worked)
            _note.Text = "That was not installed. Press Install to try again.";
        Look();
    }
}
