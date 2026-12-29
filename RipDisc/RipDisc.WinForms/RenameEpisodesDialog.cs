using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// Shows what each file of a series disc would be called and renames them when asked. Every
/// change (first episode, episode or extra) asks the rename script again, so the list is always
/// exactly what Rename will do.
/// A window of its own, so the tabs stay usable. It reads the files first and only then appears.
/// </summary>
internal sealed class RenameEpisodesDialog : RenameWindow
{
    private readonly SeriesRenamer _renamer;
    private readonly Dictionary<string, string> _kinds = new(StringComparer.OrdinalIgnoreCase);
    private int _start;
    private bool _showing;
    private CancellationTokenSource? _preview;
    private RenameReport? _loaded;

    private readonly NumericUpDown _first = new() { Minimum = 1, Maximum = 999, Width = 64 };
    private readonly ListView _list = new()
    {
        View = View.Details, FullRowSelect = true, HideSelection = false, Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle,
        HeaderStyle = ColumnHeaderStyle.Nonclickable, ShowItemToolTips = true, AccessibleName = "Files and their new names"
    };
    private readonly CheckBox _names = new() { Text = "Add the episodes' own names", AutoSize = true };
    private readonly Label _whichLabel = new() { Text = "      Which series?", AutoSize = true, Visible = false };
    private readonly ComboBox _which = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 260, Visible = false, DisplayMember = nameof(NamedShow.Text), AccessibleName = "Which series" };
    private int _showId;
    private readonly Label _message = new() { AutoSize = true, ForeColor = Theme.Muted, UseMnemonic = false, Margin = new Padding(0, 8, 0, 4) };
    private readonly FlatButton _rename = new() { Text = "Rename", Primary = true, MinimumSize = new Size(110, 32), Enabled = false };
    private readonly FlatButton _keep = new() { Text = "Keep these names", MinimumSize = new Size(110, 32) };
    private readonly FlatButton[] _marks =
    {
        new() { Text = "Episode" }, new() { Text = "Extra" }, new() { Text = "Special" }
    };
    private readonly System.Windows.Forms.Timer _delay = new() { Interval = 500 };

    /// <summary>Told when the user ticks or unticks the episodes' own names.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public Action<bool>? NamesChosen { get; init; }

    /// <summary>What was done, all attempts together, or null when the names were kept.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public RenameReport? Done { get; private set; }

    /// <summary>The folders running rips are saving into, here or below; those discs are left out.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public Func<IReadOnlyList<string>> Busy { get; init; } = Array.Empty<string>;
    /// <summary>Earlier discs of the season still being ripped ("Disc1"): the numbers are a guess until they are done.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public Func<IReadOnlyList<string>> NotFinished { get; init; } = Array.Empty<string>;
    /// <summary>What each file is, by its original name, when that is known already; and what the user said here.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public IReadOnlyDictionary<string, string> Kinds
    {
        get => _kinds;
        init { foreach (var (name, kind) in value) _kinds[name] = kind; }
    }
    private IReadOnlyList<string> _busy = Array.Empty<string>(); // as in the list on screen

    public RenameEpisodesDialog(SeriesRenamer renamer, string folder, bool episodeNames) : base(folder)
    {
        _names.Checked = episodeNames;
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        _renamer = renamer;
        // "The World at War - Season 3 - Disc2": says which one, as several can be open
        Text = "Name the episodes? - " + string.Join(" - ", folder.Split('\\', StringSplitOptions.RemoveEmptyEntries).Skip(2));
        Font = Theme.Body;
        BackColor = Theme.Window;
        StartPosition = FormStartPosition.Manual;
        ClientSize = new Size(860, 480);
        MinimumSize = new Size(640, 360);

        foreach (var heading in new[] { "Now", "Length", "Becomes", "Note" })
            _list.Columns.Add(heading);
        _list.ClientSizeChanged += (_, _) => FitColumns();

        var card = new Card("Name the episodes?") { AutoSize = false, Dock = DockStyle.Fill };
        card.Add(new Label { Text = folder, AutoSize = true, Font = Theme.Small, ForeColor = Theme.Muted, UseMnemonic = false, Margin = new Padding(0, 0, 0, 4) });
        card.Add(new Row((new Label { Text = "First episode number", AutoSize = true }, false), (_first, false),
            (new Label { Text = "      Selected files are:", AutoSize = true }, false), (_marks[0], false), (_marks[1], false), (_marks[2], false)));
        card.Add(new Row((_names, false), (_whichLabel, false), (_which, false)));
        card.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        card.Controls.Add(_list, 0, card.RowCount++);
        card.Add(_message);

        var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, Margin = Padding.Empty };
        buttons.Controls.Add(_keep);
        buttons.Controls.Add(_rename);
        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(12) };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        grid.Controls.Add(card);
        grid.Controls.Add(buttons);
        Controls.Add(grid);
        AcceptButton = _rename;
        CancelButton = _keep;

        _delay.Tick += async (_, _) => { _delay.Stop(); await PreviewAsync(); };
        _first.ValueChanged += (_, _) =>
        {
            if (_showing)
                return;
            _start = (int)_first.Value;
            WaitForPreview();
        };
        _names.CheckedChanged += (_, _) =>
        {
            NamesChosen?.Invoke(_names.Checked);
            WaitForPreview();
        };
        _which.SelectedIndexChanged += (_, _) =>
        {
            if (_showing || _which.SelectedItem is not NamedShow show)
                return;
            _showId = show.Id;
            WaitForPreview();
        };
        foreach (var mark in _marks)
            mark.Click += (_, _) => Mark(mark.Text);
        _rename.Click += async (_, _) => await RenameAsync();
        _keep.Click += (_, _) => Close();
        Shown += (_, _) => Say(_message.Text, _message.ForeColor); // wrapped to the real width
        FormClosing += (_, _) => { if (!Renaming) _preview?.Cancel(); };
        Disposed += (_, _) => { _preview?.Cancel(); _delay.Dispose(); };
        ResumeLayout(false);
        PerformLayout();
    }

    /// <summary>Reads the files and works out their names. The number to rename; null when that failed.</summary>
    public async Task<int?> LoadAsync()
    {
        await PreviewAsync();
        return IsDisposed || _loaded == null ? null : _loaded.Items.Count(i => !i.Skip);
    }

    /// <summary>What went wrong, or that there is nothing to rename.</summary>
    public string Message => _message.Text;

    // Column widths are not scaled with the window, so they are shares of it
    private void FitColumns()
    {
        var shares = new[] { 0.21, 0.08, 0.53, 0.17 };
        for (var i = 0; i < shares.Length; i++)
        {
            var width = (int)(_list.ClientSize.Width * shares[i]);
            if (_list.Columns[i].Width != width)
                _list.Columns[i].Width = width;
        }
    }

    private void Mark(string kind)
    {
        if (_list.SelectedItems.Count == 0)
        {
            Say("Click a file in the list first (Ctrl+click for several).", Theme.Bad);
            return;
        }
        foreach (ListViewItem row in _list.SelectedItems)
            _kinds[((RenameItem)row.Tag!).OriginalName] = kind;
        WaitForPreview();
    }

    // The list no longer shows what Rename would do, until the new preview is in
    private void WaitForPreview()
    {
        _rename.Enabled = false;
        _preview?.Cancel();
        _delay.Stop();
        _delay.Start();
    }

    private async Task PreviewAsync()
    {
        _preview?.Cancel();
        var mine = _preview = new CancellationTokenSource();
        _rename.Enabled = false;
        Say("Reading the files' lengths...", Theme.Muted);
        var busy = Busy();
        try
        {
            var report = await _renamer.RunAsync(Folder, apply: false, _start, _kinds, mine.Token, _names.Checked, _showId, busy);
            if (IsDisposed || mine.IsCancellationRequested)
                return;
            _loaded = report;
            _busy = busy;
            Show(report);
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) when (ex is InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            if (!IsDisposed && !mine.IsCancellationRequested)
                Say(ex.Message, Theme.Bad);
        }
    }

    private void Show(RenameReport report)
    {
        var selected = _list.SelectedItems.Cast<ListViewItem>().Select(r => r.Text).ToHashSet();
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var item in report.Items)
        {
            var length = item.DurationSec is { } s and > 0 ? TimeSpan.FromSeconds(s).ToString(s >= 3600 ? @"h\:mm\:ss" : @"m\:ss") : "?";
            _list.Items.Add(new ListViewItem(new[] { item.OriginalName, length, item.Skip ? "(not renamed)" : item.NewName, item.Note })
            {
                ToolTipText = item.Skip ? item.Note : $"{item.NewName}\n{item.Note}".TrimEnd(),
                Tag = item, Selected = selected.Contains(item.OriginalName),
                ForeColor = item.Skip ? Theme.Muted : item.Kind == "Episode" ? Theme.Ink : Theme.Link
            });
        }
        _list.EndUpdate();

        var episode = report.Items.Where(i => i.Kind == "Episode")
            .Select(i => System.Text.RegularExpressions.Regex.Match(i.NewName, @"-E(\d+)(?: - .+)?\.[^.]+$")).FirstOrDefault(m => m.Success);
        if (_start == 0 && episode != null)
        {
            _showing = true;
            _first.Value = Math.Clamp(int.Parse(episode.Groups[1].Value), 1, 999);
            _showing = false;
        }
        ShowSeries(report.Names);
        var names = _names.Checked && report.Names?.Message is { Length: > 0 } said ? " " + said : "";
        var count = report.Items.Count(i => !i.Skip);
        _rename.Enabled = count > 0;
        if (report.LeftOutText is { Length: > 0 } left)
            Say((count > 0 ? $"{count} file(s) will be renamed. An undo script is put beside the files. " : "There is nothing to rename yet. ") + left + names, Theme.Ink);
        else if (count > 0 && NotFinished() is { Count: > 0 } ripping)
            Say($"{string.Join(" and ", ripping)} is still being ripped, so these episode numbers may be wrong. Better wait until it is finished, or check them first.{names}", Theme.Bad);
        else if (count == 0)
            Say("There is nothing to rename here: the files already have their names." + names, Theme.Muted);
        else
            Say($"{count} file(s) will be renamed. Extras and specials go to the series' Season 0 folder. An undo script is put beside the files.{names}", Theme.Muted);
    }

    // Asked only when several series share the title
    private void ShowSeries(EpisodeNameSource? names)
    {
        _showing = true;
        var choices = _names.Checked ? names?.Choices ?? Array.Empty<NamedShow>() : Array.Empty<NamedShow>();
        _which.Visible = _whichLabel.Visible = choices.Count > 1;
        _which.Items.Clear();
        _which.Items.AddRange(choices.ToArray<object>());
        _which.SelectedItem = choices.FirstOrDefault(c => c.Id == names?.Show?.Id);
        _showing = false;
    }

    private async Task RenameAsync()
    {
        // Never rename anything but what the list shows
        if (!Busy().SequenceEqual(_busy, StringComparer.OrdinalIgnoreCase))
        {
            await PreviewAsync();
            if (!IsDisposed && _rename.Enabled)
                Say("A rip has started or finished, so the list was updated. Check it, then press Rename again. " + _loaded?.LeftOutText, Theme.Ink);
            return;
        }
        Renaming = true;
        _rename.Enabled = false;
        AllowChanges(false);
        Say("Renaming...", Theme.Muted);
        string? problem = null;
        try
        {
            var report = await _renamer.RunAsync(Folder, apply: true, _start, _kinds, default, _names.Checked, _showId, _busy);
            Done = report with { Renamed = report.Renamed + (Done?.Renamed ?? 0) };
            if (report.Failed > 0)
                problem = "The undo list, rename-manifest.csv, could not be written there, so those files keep their names. Is it open in another program? Close it, then press Try again.";
            if (report.LockedText() is { Length: > 0 } locked)
            {
                problem = $"{(report.Renamed > 0 ? $"{report.Renamed} file(s) renamed. " : "")}{locked} {problem}".TrimEnd();
                // On its own a file can look like something else: it stays what it was in the whole list
                foreach (var file in report.Locked!.Where(f => f.Kind.Length > 0))
                    _kinds[file.Name] = file.Kind;
            }
        }
        catch (Exception ex) when (ex is InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            problem = ex.Message;
        }
        Renaming = false;
        // Later discs count on from the names just given
        foreach (var other in Open.OfType<RenameEpisodesDialog>().Where(d => d != this && !d.Renaming).ToList())
            other.WaitForPreview();
        if (problem == null)
        {
            Close();
            return;
        }
        AllowChanges(true);
        _keep.Text = "Close";
        _rename.Text = "Try again";
        await PreviewAsync(); // the list now holds what is left
        if (!IsDisposed)
            Say(problem = _rename.Enabled ? problem : $"{problem} {_message.Text}", Theme.Bad);
        // Says so when the file is free
        var waiting = Done?.Locked ?? Array.Empty<LockedFile>();
        while (waiting.Count > 0 && !IsDisposed && _message.Text == problem)
        {
            await Task.Delay(1000);
            if (!IsDisposed && _message.Text == problem && _rename.Enabled && !waiting.Any(f => FileUse.InUse(f.Path)))
                Say($"{(waiting.Count == 1 ? $"{waiting[0].Name} is" : "Those files are")} free now. Press Try again.", Theme.Ink);
        }
    }

    private void AllowChanges(bool on)
    {
        foreach (var control in new Control[] { _keep, _first, _list, _names, _which }.Concat(_marks))
            control.Enabled = on;
    }

    private void Say(string text, Color colour)
    {
        _message.ForeColor = colour;
        _message.MaximumSize = new Size(Math.Max(200, _list.Width), 0);
        _message.Text = text;
    }
}
