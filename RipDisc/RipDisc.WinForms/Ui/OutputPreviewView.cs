using RipDisc.Core;

namespace RipDisc.WinForms.Ui;

/// <summary>The folder a rip goes in, with one short line for each kind of file.</summary>
internal sealed class OutputPreviewView : TableLayoutPanel
{
    private readonly Label _folder = Line(Theme.Strong, Theme.Ink);
    private readonly Label _state = Line(Theme.Small, Theme.Muted);
    private readonly Label[] _what = { Line(Theme.Body, Theme.Muted), Line(Theme.Body, Theme.Muted) };
    private readonly Label[] _name = { Line(Theme.Body, Theme.Ink), Line(Theme.Body, Theme.Ink) };

    public OutputPreviewView()
    {
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        BackColor = Theme.Card;
        Margin = Padding.Empty;
        ColumnCount = 2;
        ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (var i = 0; i < 4; i++)
            RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(_folder, 0, 0);
        SetColumnSpan(_folder, 2);
        Controls.Add(_state, 0, 1);
        SetColumnSpan(_state, 2);
        _state.Margin = new Padding(0, 1, 0, 6);
        for (var i = 0; i < _what.Length; i++)
        {
            _what[i].Margin = new Padding(0, 2, 14, 2);
            _name[i].Margin = new Padding(0, 2, 0, 2);
            Controls.Add(_what[i], 0, i + 2);
            Controls.Add(_name[i], 1, i + 2);
        }
    }

    private static Label Line(Font font, Color color) => new()
    {
        AutoSize = true, Font = font, ForeColor = color, UseMnemonic = false, Margin = Padding.Empty,
        Anchor = AnchorStyles.Left | AnchorStyles.Right
    };

    public void Display(OutputPreview preview)
    {
        SuspendLayout();
        var ready = preview.Message.Length == 0;
        _folder.Visible = ready;
        _folder.Text = preview.Folder;
        _state.Text = !ready ? preview.Message : preview.Note.Length > 0 ? preview.Note : preview.FolderExists ? "Already there - new files are added to it" : "New folder";
        _state.ForeColor = ready && (preview.FolderExists || preview.Note.Length > 0) ? Theme.Link : Theme.Muted;
        for (var i = 0; i < _what.Length; i++)
        {
            _what[i].Visible = _name[i].Visible = i < preview.Files.Count;
            (_what[i].Text, _name[i].Text) = i < preview.Files.Count ? preview.Files[i] : ("", "");
        }
        ResumeLayout();
    }

    public void SetTip(ToolTip tips, string text)
    {
        foreach (Control line in Controls)
            tips.SetToolTip(line, text);
    }
}
