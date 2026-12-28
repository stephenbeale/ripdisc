using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// What the app can do, with a search box. A click (or Enter) closes it and opens that function;
/// the caller does the opening with <see cref="Picked"/>.
/// </summary>
internal sealed class HelpWindow : ThemedForm
{
    private readonly TextBox _find = new() { PlaceholderText = "For example: rename", AccessibleName = "Search help" };
    private readonly ListView _list = new()
    {
        View = View.Details, FullRowSelect = true, MultiSelect = false, HideSelection = false, Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle,
        HeaderStyle = ColumnHeaderStyle.None, ShowItemToolTips = true, AccessibleName = "Things you can do"
    };
    private readonly Label _message = new() { AutoSize = true, Font = Theme.Small, ForeColor = Theme.Muted, UseMnemonic = false, Margin = new Padding(0, 6, 0, 0) };

    /// <summary>What to open, or null when the window was just closed.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public HelpAction? Picked { get; private set; }

    public HelpWindow()
    {
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "RipDisc - help";
        Font = Theme.Body;
        BackColor = Theme.Window;
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = MaximizeBox = ShowInTaskbar = false;
        KeyPreview = true;
        ClientSize = new Size(700, 520);
        MinimumSize = new Size(480, 320);

        _list.Columns.Add("Function");
        _list.Columns.Add("What it does");
        _list.ClientSizeChanged += (_, _) => FitColumns();

        var card = new Card("What do you want to do?") { AutoSize = false, Dock = DockStyle.Fill };
        _find.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        _find.Margin = new Padding(0, 0, 0, 8);
        card.Add(_find);
        card.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        card.Controls.Add(_list, 0, card.RowCount++);
        card.Add(_message);
        var frame = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12) };
        frame.Controls.Add(card);
        Controls.Add(frame);

        _find.TextChanged += (_, _) => Fill();
        _list.MouseClick += (_, e) =>
        {
            if (e.Button == MouseButtons.Left && _list.HitTest(e.Location).Item is { } row)
                Pick(row);
        };
        ActiveControl = _find;
        Fill();
        ResumeLayout(false);
        PerformLayout();
    }

    // Up, Down and Enter work while typing
    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        switch (keyData)
        {
            case Keys.Escape:
                Close();
                return true;
            case Keys.Enter when _list.SelectedItems.Count > 0:
                Pick(_list.SelectedItems[0]);
                return true;
            case Keys.Down or Keys.Up when _list.Items.Count > 0:
                var now = _list.SelectedIndices.Count > 0 ? _list.SelectedIndices[0] : -1;
                var next = _list.Items[Math.Clamp(now + (keyData == Keys.Down ? 1 : -1), 0, _list.Items.Count - 1)];
                next.Selected = next.Focused = true;
                next.EnsureVisible();
                return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    private void Pick(ListViewItem row)
    {
        Picked = ((HelpTopic)row.Tag!).Action;
        DialogResult = DialogResult.OK;
    }

    private void Fill()
    {
        var found = HelpTopics.Search(_find.Text);
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var topic in found)
            _list.Items.Add(new ListViewItem(new[] { topic.Name, topic.Does }) { Tag = topic, ToolTipText = topic.Does, ForeColor = Theme.Ink });
        if (found.Count > 0)
            _list.Items[0].Selected = _list.Items[0].Focused = true;
        _list.EndUpdate();
        _message.Text = found.Count > 0 ? "Click one to go there, or press Enter." : "Nothing found. Try one word, such as rename, folder or music.";
        FitColumns();
    }

    // Column widths are not scaled with the window, so they are shares of it
    private void FitColumns()
    {
        var first = (int)(_list.ClientSize.Width * 0.46);
        if (_list.Columns.Count < 2 || _list.Columns[0].Width == first && _list.Columns[1].Width == _list.ClientSize.Width - first)
            return;
        _list.Columns[0].Width = first;
        _list.Columns[1].Width = _list.ClientSize.Width - first;
    }
}
