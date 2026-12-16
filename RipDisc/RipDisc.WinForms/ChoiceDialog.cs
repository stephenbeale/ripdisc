namespace RipDisc.WinForms;

/// <summary>A list of options with OK / Cancel; used for <see cref="RipDisc.Core.IRipUI.Choose"/>.</summary>
public class ChoiceDialog : Form
{
    private readonly ListBox _list;

    public int SelectedIndex => _list.SelectedIndex;

    public ChoiceDialog(string prompt, IReadOnlyList<string> options)
    {
        Text = "RipDisc";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = MaximizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(460, 280);
        Padding = new Padding(10);

        var label = new Label { Text = prompt.Trim(), Dock = DockStyle.Top, AutoSize = false, Height = 40 };
        _list = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
        foreach (var option in options)
            _list.Items.Add(option);
        if (_list.Items.Count > 0)
            _list.SelectedIndex = 0;

        var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Width = 90 };
        var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Width = 90 };
        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = 40,
            Padding = new Padding(0, 6, 0, 0)
        };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);

        _list.DoubleClick += (_, _) => { if (_list.SelectedIndex >= 0) { DialogResult = DialogResult.OK; Close(); } };

        Controls.Add(_list);
        Controls.Add(buttons);
        Controls.Add(label);
        AcceptButton = ok;
        CancelButton = cancel;
    }
}
