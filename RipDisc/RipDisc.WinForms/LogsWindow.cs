using System.Diagnostics;
using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>Recent rips on the left, the log of the picked one on the right. A window of its own, so the tabs stay usable.</summary>
internal sealed class LogsWindow : ThemedForm
{
    private readonly Func<IReadOnlyList<string>> _folders;
    private readonly Func<IReadOnlyCollection<string>> _running;
    private IReadOnlyList<RipLog> _logs = Array.Empty<RipLog>();
    private int _request;
    private static readonly string[] Headings = { "Started", "Title", "Result" };
    private int _sortBy;
    private bool _descending = true; // the newest first

    private readonly TextBox _find = new() { PlaceholderText = "Find a title", AccessibleName = "Find a title" };
    private readonly ListView _list = new()
    {
        View = View.Details, FullRowSelect = true, HideSelection = false, MultiSelect = false, Dock = DockStyle.Fill,
        BorderStyle = BorderStyle.FixedSingle, HeaderStyle = ColumnHeaderStyle.Clickable, AccessibleName = "Recent rips"
    };
    private readonly RichTextBox _text = new()
    {
        Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Theme.LogBack, ForeColor = Theme.LogText,
        Font = Theme.Mono, DetectUrls = false, HideSelection = false, AccessibleName = "Log"
    };
    private readonly Label _state = new() { AutoSize = true, ForeColor = Theme.Muted, Font = Theme.Small, UseMnemonic = false };
    private readonly FlatButton _notepad = new() { Text = "Open in Notepad", Enabled = false };
    private readonly FlatButton _show = new() { Text = "Show in folder", Enabled = false };
    private readonly FlatButton _refresh = new() { Text = "Refresh" };

    /// <param name="running">Logs that rips in this window are writing now.</param>
    public LogsWindow(Func<IReadOnlyList<string>> folders, Func<IReadOnlyCollection<string>> running, string? first = null)
    {
        (_folders, _running) = (folders, running);
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "RipDisc - logs";
        Font = Theme.Body;
        BackColor = Theme.Window;
        ClientSize = new Size(1080, 640);
        MinimumSize = new Size(700, 380);
        foreach (var heading in Headings)
            _list.Columns.Add(heading);
        _list.ClientSizeChanged += (_, _) => FitColumns();

        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 3, Padding = new Padding(12) };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58));
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _find.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        _state.Anchor = AnchorStyles.Left;
        grid.Controls.Add(_find, 0, 0);
        grid.Controls.Add(_state, 1, 0);
        grid.Controls.Add(_list, 0, 1);
        grid.Controls.Add(_text, 1, 1);
        var buttons = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, 6, 0, 0) };
        buttons.Controls.AddRange(new Control[] { _notepad, _show, _refresh });
        grid.Controls.Add(buttons, 1, 2);
        Controls.Add(grid);

        _find.TextChanged += (_, _) => Fill();
        _list.ColumnClick += (_, e) =>
        {
            // The same heading again turns the order round; dates start with the newest
            _descending = e.Column == _sortBy ? !_descending : e.Column == 0;
            _sortBy = e.Column;
            Fill();
        };
        _list.SelectedIndexChanged += async (_, _) => await ShowPickedAsync();
        _list.DoubleClick += (_, _) => Start("notepad.exe", Picked?.Path);
        _notepad.Click += (_, _) => Start("notepad.exe", Picked?.Path);
        _show.Click += (_, _) => { if (Picked is { } log) Start("explorer.exe", "/select,", log.Path); };
        _refresh.Click += async (_, _) => await LoadAsync();
        Shown += async (_, _) => await LoadAsync(first);
        KeyPreview = true;
        KeyDown += (_, e) => { if (e.KeyCode == Keys.Escape) Close(); };
        ResumeLayout(false);
        PerformLayout();
    }

    private RipLog? Picked => _list.SelectedItems.Count == 1 ? (RipLog)_list.SelectedItems[0].Tag! : null;

    private void FitColumns()
    {
        var shares = new[] { 0.25, 0.52, 0.22 };
        for (var i = 0; i < shares.Length; i++)
            _list.Columns[i].Width = (int)(_list.ClientSize.Width * shares[i]);
    }

    /// <param name="pick">The log to show; null keeps the one shown.</param>
    public async Task LoadAsync(string? pick = null)
    {
        if (pick != null)
            _find.Text = ""; // it may not match what was looked for
        _refresh.Enabled = false;
        _state.Text = "Reading the logs...";
        var folders = _folders();
        _logs = await Task.Run(() => RipLogs.Recent(folders));
        if (IsDisposed)
            return;
        _refresh.Enabled = true;
        Fill(pick);
    }

    // Rips of one title, or with one result, stay newest first
    private IEnumerable<RipLog> Sorted(IEnumerable<RipLog> logs)
    {
        var byTitle = StringComparer.CurrentCultureIgnoreCase;
        return (_sortBy, _descending) switch
        {
            (0, true) => logs.OrderByDescending(l => l.When),
            (0, false) => logs.OrderBy(l => l.When),
            (1, false) => logs.OrderBy(l => l.What, byTitle).ThenByDescending(l => l.When),
            (1, true) => logs.OrderByDescending(l => l.What, byTitle).ThenByDescending(l => l.When),
            (_, false) => logs.OrderBy(l => l.Result).ThenByDescending(l => l.When),
            _ => logs.OrderByDescending(l => l.Result).ThenByDescending(l => l.When)
        };
    }

    private void Fill(string? pick = null)
    {
        var picked = pick ?? Picked?.Path;
        var running = _running();
        _list.BeginUpdate();
        for (var i = 0; i < Headings.Length; i++)
            _list.Columns[i].Text = i == _sortBy ? $"{Headings[i]} {(_descending ? '\u25BC' : '\u25B2')}" : Headings[i];
        _list.Items.Clear();
        foreach (var log in Sorted(_logs.Where(l => l.What.Contains(_find.Text.Trim(), StringComparison.CurrentCultureIgnoreCase))))
        {
            var (result, colour) = log.Result switch
            {
                LogResult.Finished => ("Finished", Theme.Good),
                LogResult.Failed => ("Failed", Theme.Bad),
                _ when running.Contains(log.Path, StringComparer.OrdinalIgnoreCase) => ("Running", Theme.Link),
                _ => ("Not finished", Theme.Muted)
            };
            var row = new ListViewItem(new[] { log.When.ToString("d MMM HH:mm"), log.What, result }) { Tag = log, UseItemStyleForSubItems = false };
            row.SubItems[2].ForeColor = colour;
            _list.Items.Add(row);
        }
        var select = _list.Items.Cast<ListViewItem>().FirstOrDefault(r => string.Equals(((RipLog)r.Tag!).Path, picked, StringComparison.OrdinalIgnoreCase)) ?? _list.Items.Cast<ListViewItem>().FirstOrDefault();
        if (select != null)
        {
            select.Selected = true;
            select.EnsureVisible();
        }
        _list.EndUpdate();
        FitColumns(); // the scroll bar may have come or gone
        if (select == null)
        {
            _text.Clear();
            _state.Text = _logs.Count == 0 ? "No logs yet" : "No rip with that name in the recent logs";
        }
    }

    private async Task ShowPickedAsync()
    {
        var log = Picked;
        _notepad.Enabled = _show.Enabled = log != null;
        if (log == null)
            return;
        var request = ++_request;
        _state.Text = log.Path;
        var text = await Task.Run(() => RipLogs.ReadText(log.Path));
        if (IsDisposed || request != _request)
            return;
        _text.Text = text;
        // The end says how it went
        _text.SelectionStart = _text.TextLength;
        _text.ScrollToCaret();
    }

    private void Start(string program, params string?[] arguments)
    {
        if (arguments.Any(a => a == null))
            return;
        // explorer.exe wants /select,"path" as one piece
        var line = arguments.Length == 2 ? $"{arguments[0]}\"{arguments[1]}\"" : $"\"{arguments[0]}\"";
        try { using var _ = Process.Start(new ProcessStartInfo(program, line) { UseShellExecute = true }); }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            MessageBox.Show(this, $"{program} could not be started: {ex.Message}", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
