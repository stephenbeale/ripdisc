using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>Gives a drive a name of the user's own.</summary>
internal sealed class NameDriveDialog : ThemedForm
{
    /// <summary>The names every tab uses.</summary>
    public static DriveNames Names { get; } = new(AppSettings.DefaultPath);

    private readonly TextBox _name = new() { MaxLength = 30, Width = 340, Margin = new Padding(0, 4, 0, 4) };

    public NameDriveDialog(string letter, string calledNow)
    {
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "Name this drive";
        Font = Theme.Body;
        BackColor = Theme.Window;
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = MaximizeBox = ShowInTaskbar = ShowIcon = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        _name.Text = Names.NameOf(letter) ?? "";
        _name.AccessibleName = "Name";
        _name.PlaceholderText = "Like: Films disk, Top drive";
        Label Text_(string text, Color colour) => new() { Text = text, AutoSize = true, MaximumSize = new Size(340, 0), UseMnemonic = false, ForeColor = colour };
        var save = new FlatButton { Text = "Save", Primary = true, MinimumSize = new Size(90, 30), DialogResult = DialogResult.OK };
        var cancel = new FlatButton { Text = "Cancel", MinimumSize = new Size(90, 30), DialogResult = DialogResult.Cancel };
        var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, Margin = new Padding(0, 10, 0, 0) };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(save);
        var layout = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Padding = new Padding(16, 14, 16, 12) };
        layout.Controls.Add(Text_($"Your name for {calledNow}", Theme.Ink));
        layout.Controls.Add(_name);
        layout.Controls.Add(Text_("Only RipDisc uses it. It stays with the drive if its letter changes. Leave it empty to remove it.", Theme.Muted));
        layout.Controls.Add(buttons);
        Controls.Add(layout);
        AcceptButton = save;
        CancelButton = cancel;
        ResumeLayout(false);
        PerformLayout();
    }

    /// <summary>Asks for the name and saves it. False when nothing was changed or it could not be saved to disk.</summary>
    public static bool Ask(IWin32Window owner, string letter, string calledNow)
    {
        using var dialog = new NameDriveDialog(letter, calledNow);
        if (dialog.ShowDialog(owner) != DialogResult.OK)
            return true;
        return Names.Rename(letter, dialog._name.Text);
    }

    /// <summary>Puts the current names in a drive list. Nothing is read from the drives.</summary>
    public static void Redraw(ComboBox list)
    {
        var selected = list.SelectedIndex;
        for (var i = 0; i < list.Items.Count; i++)
            list.Items[i] = list.Items[i];
        list.SelectedIndex = selected;
    }
}
