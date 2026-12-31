using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// Asks before a tab closes. The app's own window, as Windows' message boxes always put their
/// buttons at the right, away from the question, and have no dark mode.
/// </summary>
internal sealed class CloseTabDialog : ThemedForm
{
    public CloseTabDialog(string caption, bool running, string? log)
    {
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "RipDisc";
        Font = Theme.Body;
        BackColor = Theme.Window;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = MaximizeBox = ShowInTaskbar = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        var yes = new FlatButton { Text = "Yes", DialogResult = DialogResult.Yes, MinimumSize = new Size(90, 30), Margin = new Padding(0, 0, 8, 0) };
        var no = new FlatButton { Text = "No", DialogResult = DialogResult.No, MinimumSize = new Size(90, 30), Margin = new Padding(0, 0, 8, 0) };
        var buttons = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 14, 0, 0) };
        buttons.Controls.AddRange(new Control[] { yes, no });

        var rows = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Padding = new Padding(18, 16, 18, 16) };
        rows.Controls.Add(Line(running ? "Still running" : "Safe to close", Theme.Heading, running ? Theme.Bad : Theme.Ink, 0));
        rows.Controls.Add(Line(running ? $"\"{caption}\" is still running. Stop it and close the tab?" : $"Nothing is running in \"{caption}\". Close the tab?", Theme.Body, Theme.Ink, 6));
        rows.Controls.Add(buttons);
        if (log != null)
        {
            var oneFile = log.EndsWith(".log", StringComparison.OrdinalIgnoreCase);
            var show = new FlatButton { Text = oneFile ? "Show log" : "Show logs", MinimumSize = new Size(90, 30), Margin = Padding.Empty };
            show.Click += (_, _) => ShowInExplorer(log, oneFile);
            buttons.Controls.Add(show); // after Yes and No
            rows.Controls.Add(Line($"The {(oneFile ? "log stays" : "logs stay")} here: {log}", Theme.Small, Theme.Muted, 14));
        }
        Controls.Add(rows);
        // Enter and Esc keep the tab: the cross is easy to hit by mistake
        AcceptButton = CancelButton = no;
        ActiveControl = no;
        ResumeLayout(true);
    }

    public static bool Ask(IWin32Window owner, string caption, bool running, string? log)
    {
        using var dialog = new CloseTabDialog(caption, running, log);
        return dialog.ShowDialog(owner) == DialogResult.Yes;
    }

    private static Label Line(string text, Font font, Color colour, int above) => new()
    {
        Text = text, Font = font, ForeColor = colour, AutoSize = true, UseMnemonic = false, MaximumSize = new Size(460, 0), Margin = new Padding(0, above, 0, 0)
    };

    private static void ShowInExplorer(string log, bool oneFile)
    {
        var target = oneFile && File.Exists(log) ? $"/select,\"{log}\"" : $"\"{(oneFile ? Path.GetDirectoryName(log) : log)}\"";
        try { using var _ = System.Diagnostics.Process.Start("explorer.exe", target); }
        catch (System.ComponentModel.Win32Exception) { }
    }
}
