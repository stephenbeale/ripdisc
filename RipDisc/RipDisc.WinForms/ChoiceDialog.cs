using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>A question with one option to pick; used for <see cref="RipDisc.Core.IRipUI.Choose"/>. The first, safest option starts selected.</summary>
public class ChoiceDialog : ThemedForm
{
    private readonly List<RadioButton> _options = new();

    public int SelectedIndex => _options.FindIndex(o => o.Checked);

    public ChoiceDialog(string prompt, IReadOnlyList<string> options)
    {
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "RipDisc";
        Font = Theme.Body;
        BackColor = Theme.Window;
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = MaximizeBox = false;
        ShowInTaskbar = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        const int width = 540;
        var layout = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Padding = new Padding(16, 14, 16, 12) };
        layout.Controls.Add(new Label
        {
            Text = prompt.Trim(), AutoSize = true, MaximumSize = new Size(width, 0), MinimumSize = new Size(width, 0),
            UseMnemonic = false, ForeColor = Theme.Ink, Margin = new Padding(0, 0, 0, 10)
        });
        foreach (var option in options)
        {
            var button = new RadioButton
            {
                Text = option, AutoSize = false, Size = new Size(width, 24), UseMnemonic = false,
                Font = Theme.Strong, Checked = _options.Count == 0, Margin = new Padding(0, 3, 0, 3)
            };
            _options.Add(button);
            layout.Controls.Add(button);
        }

        var ok = new FlatButton { Text = "Continue", Primary = true, DialogResult = DialogResult.OK, MinimumSize = new Size(100, 32) };
        var cancel = new FlatButton { Text = "Cancel", DialogResult = DialogResult.Cancel, MinimumSize = new Size(90, 32) };
        var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Anchor = AnchorStyles.Right, Margin = new Padding(0, 12, 0, 0) };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);
        layout.Controls.Add(buttons);

        Controls.Add(layout);
        AcceptButton = ok;
        CancelButton = cancel;
        ResumeLayout(true);
    }

    // A radio button does not grow by itself when its text wraps, and film names can be long
    protected override void OnLoad(EventArgs e)
    {
        foreach (var option in _options)
        {
            var room = new Size(option.Width - LogicalToDeviceUnits(24), int.MaxValue);
            option.Height = TextRenderer.MeasureText(option.Text, option.Font, room, TextFormatFlags.WordBreak).Height + LogicalToDeviceUnits(6);
        }
        base.OnLoad(e);
    }
}
