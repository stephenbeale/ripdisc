using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// Finds an album, audiobook or course by name, or by the CD itself when no name is typed.
/// OK uses what the boxes at the bottom say; picking a row fills them.
/// </summary>
internal sealed class MusicLookupDialog : ThemedForm
{
    private readonly MusicLookup _lookup;
    private readonly bool _audiobook;
    private readonly Func<Task<(CdToc? Toc, string? Problem)>> _readDisc;
    private readonly TextBox _searchTitle = new() { AccessibleName = "Search title" };
    private readonly TextBox _searchArtist = new() { AccessibleName = "Search artist" };
    private readonly FlatButton _search = new() { Text = "Search" };
    private readonly FlatButton _fromDisc = new() { Text = "From the CD" };
    private readonly ListBox _list = new() { Dock = DockStyle.Fill, IntegralHeight = false, HorizontalScrollbar = true, AccessibleName = "Found" };
    private readonly Label _message = new() { AutoSize = true, UseMnemonic = false, Margin = new Padding(0, 4, 0, 4) };
    private readonly TextBox _title = new() { AccessibleName = "Title" };
    private readonly TextBox _artist = new() { AccessibleName = "Artist" };
    private readonly FlatButton _ok = new() { Text = "OK", Primary = true, MinimumSize = new Size(90, 30) };
    private CancellationTokenSource? _searching;

    public string PickedTitle => _title.Text.Trim();
    public string PickedArtist => _artist.Text.Trim();
    /// <summary>The picked row, while the title box still says what it said.</summary>
    public MusicMatch? Picked => _list.SelectedItem is MusicMatch m && m.Title == PickedTitle ? m : null;

    /// <param name="readDisc">Reads the CD's list of tracks, or says why that cannot be done now.</param>
    public MusicLookupDialog(string title, string artist, bool audiobook, MusicLookup lookup, Func<Task<(CdToc? Toc, string? Problem)>> readDisc)
    {
        (_lookup, _audiobook, _readDisc) = (lookup, audiobook, readDisc);
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = Theme.Body;
        BackColor = Theme.Window;
        Text = audiobook ? "RipDisc - which audiobook or course?" : "RipDisc - which album?";
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = MaximizeBox = ShowInTaskbar = false;
        ClientSize = new Size(760, 460);
        MinimumSize = new Size(600, 360);
        (_searchTitle.Text, _searchArtist.Text, _title.Text, _artist.Text) = (title, artist, title, artist);
        var who = audiobook ? "Author" : "Artist";

        var cancel = new FlatButton { Text = "Cancel", DialogResult = DialogResult.Cancel, MinimumSize = new Size(90, 30) };
        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(12) };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (var row = 0; row < 5; row++)
            grid.RowStyles.Add(row == 2 ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
        grid.Controls.Add(Wide(new Row((Text_("Title"), false), (_searchTitle, true), (Text_(who), false), (_searchArtist, true), (_search, false), (_fromDisc, false))));
        grid.Controls.Add(_message);
        grid.Controls.Add(_list);
        grid.Controls.Add(Wide(new Row((Text_("Use title"), false), (_title, true), (Text_(who), false), (_artist, true))));
        var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, Margin = new Padding(0, 6, 0, 0) };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(_ok);
        grid.Controls.Add(buttons);
        Controls.Add(grid);
        CancelButton = cancel;
        AcceptButton = _ok;

        // Enter searches from the search boxes, otherwise it is OK
        foreach (var box in new[] { _searchTitle, _searchArtist })
        {
            box.Enter += (_, _) => AcceptButton = _search;
            box.Leave += (_, _) => AcceptButton = _ok;
        }
        _search.Click += async (_, _) => await FindAsync(byDisc: false);
        _fromDisc.Click += async (_, _) => await FindAsync(byDisc: true);
        _list.SelectedIndexChanged += (_, _) =>
        {
            if (_list.SelectedItem is MusicMatch m)
            {
                (_title.Text, _artist.Text) = (m.Title, m.Artist);
                if (m.FirstTrack.Length > 0)
                    Say($"First track: {m.FirstTrack}. Last: {m.LastTrack}.", Theme.Ink);
            }
        };
        _list.DoubleClick += (_, _) => { if (_list.SelectedItem != null) Accept(); };
        _ok.Click += (_, _) => Accept();
        Shown += async (_, _) => { _list.Focus(); await FindAsync(byDisc: _searchTitle.Text.Trim().Length + _searchArtist.Text.Trim().Length == 0); };
        FormClosed += (_, _) => _searching?.Cancel();
        ResumeLayout(false);
        PerformLayout();
    }

    private static Label Text_(string text) => new() { Text = text, AutoSize = true };
    private static Row Wide(Row row) { row.Dock = DockStyle.Fill; return row; }

    private void Accept()
    {
        if (PickedTitle.Length == 0)
        {
            Say("Pick one in the list, or type a title below it.", Theme.Bad);
            return;
        }
        DialogResult = DialogResult.OK;
        Close();
    }

    private async Task FindAsync(bool byDisc)
    {
        _searching?.Cancel();
        var searching = _searching = new CancellationTokenSource();
        _list.Items.Clear();
        MusicSearch search;
        try
        {
            if (byDisc)
            {
                Say("Reading the CD's list of tracks...", Theme.Ink);
                var (toc, problem) = await _readDisc();
                if (IsDisposed || searching.IsCancellationRequested)
                    return;
                if (toc == null)
                {
                    Say($"{problem} Type a title to search by name.", Theme.Ink);
                    return;
                }
                Say($"{toc.Tracks} tracks, {VideoLengths.Text(toc.Length)}. Asking MusicBrainz...", Theme.Ink);
                search = await _lookup.ByDiscAsync(toc, searching.Token);
            }
            else
            {
                Say("Searching...", Theme.Ink);
                search = await _lookup.SearchAsync(_searchTitle.Text, _searchArtist.Text, _audiobook, searching.Token);
            }
        }
        catch (OperationCanceledException) { return; }
        if (IsDisposed || searching.IsCancellationRequested)
            return;
        _list.Items.AddRange(search.Found.ToArray<object>());
        var silent = search.Unreachable.Count > 0 ? $" No answer from {string.Join(" and ", search.Unreachable)}; Search again in a minute." : "";
        Say((search.Found.Count > 0 ? "Pick the right one, or change the boxes below."
            : byDisc ? "This CD is not known there. Type a title to search by name." : "Nothing found. Try fewer words, or type it below.") + silent, Theme.Ink);
        // The CD itself says what it is, unless several albums have it
        if (byDisc && search.Found.Count == 1)
            _list.SelectedIndex = 0;
    }

    private void Say(string text, Color colour)
    {
        _message.ForeColor = colour;
        _message.MaximumSize = new Size(Math.Max(200, ClientSize.Width - LogicalToDeviceUnits(30)), 0);
        _message.Text = text;
    }
}
