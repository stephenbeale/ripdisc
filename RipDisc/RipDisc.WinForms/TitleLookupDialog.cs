using RipDisc.WinForms.Ui;
using RipDisc.Core;

namespace RipDisc.WinForms;

/// <summary>
/// Searches IMDb for the title and lets the user pick a match, or correct the title and year
/// by hand. OK always uses what the two boxes say; picking a row fills them.
/// </summary>
public class TitleLookupDialog : ThemedForm
{
    private readonly TitleLookup _lookup;
    private readonly string _originalTitle;
    private readonly TextBox _search = new() { Width = 390 };
    private readonly FlatButton _searchButton = new() { Text = "Search", AutoSize = true };
    private readonly ListBox _list = new() { Dock = DockStyle.Fill, IntegralHeight = false, HorizontalScrollbar = true };
    private readonly Label _message = new() { AutoSize = true, Margin = new Padding(3, 4, 3, 4) };
    private readonly TextBox _title = new() { Width = 390 };
    private readonly TextBox _year = new() { Width = 60, MaxLength = 4 };
    private readonly FlatButton _ok = new() { Text = "OK", AutoSize = true, MinimumSize = new Size(90, 28) };
    private CancellationTokenSource? _searching;

    public string PickedTitle => _title.Text.Trim();
    public string PickedYear => _year.Text.Trim();
    /// <summary>The row picked in the list, if any.</summary>
    public TitleCandidate? Picked => _list.SelectedItem as TitleCandidate;
    /// <summary>The picked row's IMDb id, while the title box still says what the row said.</summary>
    public string PickedImdbId => _list.SelectedItem is TitleCandidate c && FolderName.Clean(c.Title) == PickedTitle ? c.ImdbId : "";
    /// <summary>The last picked row, while the title box still says what it said.</summary>
    public bool PickedSeries => _list.SelectedItem is TitleCandidate { IsSeries: true } c && FolderName.Clean(c.Title) == PickedTitle;

    public TitleLookupDialog(string title, string year, TitleLookup lookup)
    {
        _lookup = lookup;
        _originalTitle = title;
        BackColor = Theme.Window;
        Text = "RipDisc - which title and year?";
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = MaximizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(620, 420);
        MinimumSize = new Size(560, 340);

        _search.Text = title;
        _title.Text = title;
        _year.Text = year;

        var cancel = new FlatButton { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(90, 28) };
        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(10) };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (var row = 0; row < 5; row++)
            grid.RowStyles.Add(row == 2 ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
        grid.Controls.Add(Row("Search:", _search, _searchButton));
        grid.Controls.Add(_message);
        grid.Controls.Add(_list);
        grid.Controls.Add(Row("Title:", _title, new Label { Text = "Year:", AutoSize = true, Margin = new Padding(10, 7, 3, 0) }, _year));
        grid.Controls.Add(Row("", _ok, cancel, new Label { Text = "The year goes in the folder's name. Empty: no year.", AutoSize = true, ForeColor = Theme.Muted, Margin = new Padding(10, 9, 3, 0) }));
        Controls.Add(grid);
        CancelButton = cancel;
        AcceptButton = _ok;

        // Enter searches while the search box has the focus, otherwise it is OK
        _search.Enter += (_, _) => AcceptButton = _searchButton;
        _search.Leave += (_, _) => AcceptButton = _ok;
        _searchButton.Click += async (_, _) => await SearchAsync();
        _list.SelectedIndexChanged += (_, _) =>
        {
            if (_list.SelectedItem is not TitleCandidate c)
                return;
            _title.Text = FolderName.Clean(c.Title);
            _year.Text = c.Year;
        };
        _list.DoubleClick += (_, _) => { if (_list.SelectedItem != null) Accept(); };
        _ok.Click += (_, _) => Accept();
        Shown += async (_, _) => { _list.Focus(); await SearchAsync(); };
        FormClosed += (_, _) => _searching?.Cancel();
    }

    private static FlowLayoutPanel Row(string label, params Control[] controls)
    {
        var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 2, 0, 2) };
        row.Controls.Add(new Label { Text = label, AutoSize = true, MinimumSize = new Size(55, 0), Margin = new Padding(3, 7, 3, 0) });
        row.Controls.AddRange(controls);
        return row;
    }

    private void Accept()
    {
        if (PickedTitle.Length == 0 || (PickedYear.Length > 0 && !MovieFolder.IsYear(PickedYear)))
        {
            _message.Text = PickedTitle.Length == 0 ? "Type a title." : "The year needs four digits, like 2011, or leave it empty.";
            _message.ForeColor = Theme.Bad;
            return;
        }
        DialogResult = DialogResult.OK;
        Close();
    }

    private async Task SearchAsync()
    {
        var text = _search.Text.Trim();
        if (text.Length == 0)
            return;
        _searching?.Cancel();
        var searching = _searching = new CancellationTokenSource();
        _list.Items.Clear();
        _message.ForeColor = Theme.Ink;
        _message.Text = "Searching IMDb...";
        try
        {
            var found = await _lookup.SearchAsync(text, searching.Token);
            if (IsDisposed || searching.IsCancellationRequested)
                return;
            _list.Items.AddRange(found.ToArray<object>());
            _message.Text = found.Count == 0
                ? "Nothing found. Try other words, or type the title and year below."
                : "Pick the right one. Not here? Search again, for example with the year or an actor.";
            // Only a film of the same name is picked for the user, and only over an untouched title
            if (found.Count > 0 && TitleLookup.IsSameFilm(found[0], text) && _title.Text.Trim() == _originalTitle && PickedYear.Length == 0)
                _list.SelectedIndex = 0;
        }
        catch (Exception ex) when (ex is HttpRequestException or OperationCanceledException)
        {
            if (!IsDisposed && !searching.IsCancellationRequested)
                _message.Text = "IMDb could not be reached. Type the title and year below.";
        }
    }
}
