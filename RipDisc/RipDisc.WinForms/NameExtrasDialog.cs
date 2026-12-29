using System.Diagnostics;
using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// Names the extras ripped into a series' Season 0 folder. No list says what they are, so the
/// user plays each one from here and types it, or leaves it as just a number.
/// </summary>
internal sealed class NameExtrasDialog : RenameWindow
{
    private sealed record Line(string Name, Label Length, TextBox What, Label Becomes);

    private readonly NumericUpDown _season = new() { Minimum = 0, Maximum = 99, Width = 64, AccessibleName = "Season" };
    private readonly NumericUpDown _disc = new() { Minimum = 0, Maximum = 99, Width = 64, AccessibleName = "Disc" };
    private readonly TableLayoutPanel _table = new() { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 4, BackColor = Theme.Card };
    private readonly Label _message = new() { AutoSize = true, ForeColor = Theme.Muted, UseMnemonic = false, Margin = new Padding(0, 8, 0, 4) };
    private readonly FlatButton _rename = new() { Text = "Rename", Primary = true, MinimumSize = new Size(110, 32), Enabled = false };
    private readonly FlatButton _keep = new() { Text = "Keep these names", MinimumSize = new Size(110, 32) };
    private readonly List<Line> _lines = new();

    /// <summary>Whether a rip is saving into the folder now.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public Func<bool> Busy { get; init; } = () => false;

    public int Renamed { get; private set; }
    public string Message => _message.Text;

    public NameExtrasDialog(string folder) : base(folder)
    {
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "Name the extras? - " + SeriesExtras.TitleOf(folder);
        Font = Theme.Body;
        BackColor = Theme.Window;
        StartPosition = FormStartPosition.Manual;
        ClientSize = new Size(960, 480);
        MinimumSize = new Size(700, 440);

        var card = new Card("Name the extras?") { AutoSize = false, Dock = DockStyle.Fill };
        card.Add(new Label { Text = folder, AutoSize = true, Font = Theme.Small, ForeColor = Theme.Muted, UseMnemonic = false, Margin = new Padding(0, 0, 0, 4) });
        card.Add(new Row((new Label { Text = "They belong to season", AutoSize = true }, false), (_season, false),
            (new Label { Text = "      From disc (0 = not in the name)", AutoSize = true }, false), (_disc, false)));
        foreach (var share in new[] { 18f, 0f, 32f, 50f })
            _table.ColumnStyles.Add(share == 0 ? new ColumnStyle(SizeType.AutoSize) : new ColumnStyle(SizeType.Percent, share));
        card.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        card.Controls.Add(new ScrollArea(_table) { BackColor = Theme.Card, Margin = new Padding(0, 6, 0, 0) }, 0, card.RowCount++);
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
        CancelButton = _keep;
        _season.ValueChanged += (_, _) => ShowNames();
        _disc.ValueChanged += (_, _) => ShowNames();
        _rename.Click += async (_, _) => await RenameAsync();
        _keep.Click += (_, _) => Close();
        ResumeLayout(false);
        PerformLayout();
    }

    /// <summary>Lists the files that still have the disc's names, with their lengths, and returns how many.</summary>
    public async Task<int> LoadAsync()
    {
        IReadOnlyList<string> files;
        try
        {
            files = await Task.Run(() => SeriesExtras.Unnamed(Folder));
            if (IsDisposed)
                return 0;
            var (season, disc) = SeriesExtras.Guess(Folder);
            (_season.Value, _disc.Value) = (Math.Min(season, 99), Math.Min(disc, 99));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Say(ex.Message, Theme.Bad);
            return 0;
        }
        if (files.Count == 0)
        {
            Say("There is nothing to rename here: the extras already have their names.", Theme.Muted);
            return 0;
        }

        _table.SuspendLayout();
        foreach (var (heading, column) in new[] { "File (click to play)", "Length", "What is it? (may stay empty)", "Becomes" }.Select((h, i) => (h, i)))
            _table.Controls.Add(Cell(heading, Theme.Muted), column, 0);
        var prefix = SeriesExtras.TitleOf(Folder) + "-"; // the same on every line
        foreach (var name in files)
        {
            var play = new LinkLabel { Text = name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ? name[prefix.Length..] : name, AutoSize = true, UseMnemonic = false, LinkColor = Theme.Link, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 8, 6), TabStop = false };
            play.LinkClicked += (_, _) => Play(name);
            var line = new Line(name, Cell("", Theme.Ink), new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, MaxLength = 50, Margin = new Padding(0, 3, 8, 3), AccessibleName = "What is " + name }, Cell("", Theme.Ink));
            line.What.TextChanged += (_, _) => ShowNames();
            _lines.Add(line);
            foreach (var (control, column) in new Control[] { play, line.Length, line.What, line.Becomes }.Select((c, i) => (c, i)))
                _table.Controls.Add(control, column, _lines.Count);
        }
        _table.ResumeLayout();
        ShowNames();
        var lengths = await VideoLengths.ReadAsync(Folder, files);
        if (IsDisposed)
            return 0;
        foreach (var line in _lines)
            line.Length.Text = lengths.TryGetValue(line.Name, out var length) ? VideoLengths.Text(length) : "?";
        return files.Count;
    }

    private static Label Cell(string text, Color colour) =>
        new() { Text = text, AutoSize = true, UseMnemonic = false, ForeColor = colour, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 8, 6) };

    private IReadOnlyList<ExtraRename> Plan() =>
        SeriesExtras.Plan(Folder, (int)_season.Value, (int)_disc.Value, _lines.Select(l => (l.Name, l.What.Text)));

    private void ShowNames()
    {
        if (_lines.Count == 0)
            return;
        try
        {
            foreach (var (line, now) in _lines.Zip(Plan()))
                line.Becomes.Text = now.NewName;
            Say($"{_lines.Count} file(s) will be renamed and stay in this folder. An undo script is put beside them.", Theme.Muted);
            _rename.Enabled = true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { Say(ex.Message, Theme.Bad); }
    }

    private void Play(string name)
    {
        try { using var _ = Process.Start(new ProcessStartInfo(Path.Combine(Folder, name)) { UseShellExecute = true }); }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or InvalidOperationException or FileNotFoundException) { Say($"Could not play it: {ex.Message}", Theme.Bad); }
    }

    private async Task RenameAsync()
    {
        if (Busy())
        {
            Say("A rip is saving into this folder now. Rename when it has finished.", Theme.Bad);
            return;
        }
        // Never anything but the names on screen
        var plan = _lines.Select(l => new ExtraRename(l.Name, "", l.Becomes.Text)).ToList();
        Renaming = true;
        _rename.Enabled = _keep.Enabled = _season.Enabled = _disc.Enabled = _table.Enabled = false;
        IReadOnlyList<string> kept = Array.Empty<string>();
        string? problem = null;
        try
        {
            kept = await Task.Run(() => SeriesExtras.Apply(Folder, plan));
            Renamed = plan.Count - kept.Count;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidOperationException) { problem = ex.Message; }
        Renaming = false;
        if (problem == null && kept.Count == 0)
        {
            Close();
            return;
        }
        Say(problem ?? $"{Renamed} renamed. These kept their names (open in a player?):{Environment.NewLine}{string.Join(Environment.NewLine, kept)}", Theme.Bad);
        _keep.Enabled = true;
        _keep.Text = "Close";
    }

    private void Say(string text, Color colour)
    {
        _message.ForeColor = colour;
        _message.MaximumSize = new Size(Math.Max(200, ClientSize.Width - LogicalToDeviceUnits(60)), 0);
        _message.Text = text;
    }
}
