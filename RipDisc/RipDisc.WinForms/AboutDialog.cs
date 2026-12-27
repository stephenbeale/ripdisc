using System.Reflection;
using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>The version, what the app stands on, and the licence key box.</summary>
internal sealed class AboutDialog : ThemedForm
{
    private readonly LicenceStore _licences = new();
    private readonly Label _state = new() { AutoSize = true, MaximumSize = new Size(440, 0), Margin = new Padding(0, 0, 0, 4) };
    private readonly TextBox _key = new() { Multiline = true, Height = 62, Font = Theme.MonoSmall, PlaceholderText = "RD1..." };

    public static string Version =>
        Assembly.GetExecutingAssembly().GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "";

    public AboutDialog()
    {
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "About RipDisc";
        Font = Theme.Body;
        BackColor = Theme.Window;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = MaximizeBox = ShowInTaskbar = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(14);

        var about = new Card($"RipDisc {Version}") { MinimumSize = new Size(470, 0) };
        about.Add(new Label
        {
            AutoSize = true, MaximumSize = new Size(440, 0), ForeColor = Theme.Muted,
            Text = "Turns your DVDs and Blu-rays into MP4 files named for Jellyfin or Plex.\n\n" +
                   "RipDisc runs MakeMKV and HandBrake, which are separate programs with their own licences and are not included. " +
                   "Only copy discs where the law in your country allows it.\n\n" +
                   "Copyright (c) 2026 Stephen Beale. Provided as is, without warranty."
        });
        var site = new LinkLabel { Text = "github.com/stephenbeale/ripdisc", AutoSize = true, LinkColor = Theme.Link, Margin = new Padding(0, 6, 0, 0) };
        site.LinkClicked += (_, _) => SettingsDialog.OpenPage(this, "https://github.com/stephenbeale/ripdisc");
        about.Add(site);

        var licence = new Card("Licence") { MinimumSize = new Size(470, 0) };
        licence.Add(_state);
        licence.AddField("Licence key", _key);
        var enter = new FlatButton { Text = "Use this key" };
        enter.Click += (_, _) =>
        {
            var problem = _licences.Enter(_key.Text);
            ShowState(problem);
            if (problem == null)
                _key.Clear();
        };
        licence.Add(enter);

        var close = new FlatButton { Text = "Close", DialogResult = DialogResult.OK, MinimumSize = new Size(90, 30), Anchor = AnchorStyles.Right, Margin = Padding.Empty };
        var grid = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Location = new Point(14, 14) };
        grid.Controls.Add(about);
        grid.Controls.Add(licence);
        grid.Controls.Add(close);
        Controls.Add(grid);
        CancelButton = close;
        ActiveControl = close;
        ShowState(null);
        ResumeLayout(false);
        PerformLayout();
    }

    private void ShowState(string? problem)
    {
        _state.ForeColor = problem != null ? Theme.Bad : _licences.Current != null ? Theme.Good : Theme.Ink;
        _state.Text = problem ?? (_licences.Current is { } l
            ? $"{l.Edition} licence, issued to {l.Name} on {l.Issued}. Thank you!"
            : "Free edition. Every feature works without a key.");
    }
}
