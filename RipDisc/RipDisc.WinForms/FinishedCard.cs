using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>What the last rip made, with the ways to look at it. Stays until the next rip or Hide.</summary>
internal sealed class FinishedCard : UserControl
{
    private readonly Label _heading = Line(Theme.Heading);
    private readonly Label _details = Line(Theme.Body);
    private readonly Label _next = Line(Theme.Body);
    private readonly Label _warning = Line(Theme.Body);
    private readonly Label _place = Line(Theme.Small);
    private readonly FlatButton _name = new() { Text = "Name the episodes...", Primary = true };
    private readonly FlatButton _open = new() { Text = "Open folder" };
    private readonly FlatButton _log = new() { Text = "Show log" };
    private readonly FlatButton _hide = new() { Text = "Hide" };
    private IReadOnlyList<string> _folders = Array.Empty<string>();
    private IReadOnlyList<string> _toName = Array.Empty<string>();
    private string? _logFile;

    /// <summary>Folders with episodes or extras to name; their button shows only when there are any.</summary>
    public event Action<string>? NameFolder;
    public event Action<string>? OpenFolders;
    public event Action<string>? ShowLog;

    public FinishedCard()
    {
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        BackColor = Theme.Window;
        Margin = Padding.Empty;
        Padding = new Padding(0, 0, 0, 10); // the gap to the log; a docked card loses its own
        AccessibleName = "Finished rip";
        var card = new Card { Dock = DockStyle.Top };
        foreach (var line in new[] { _heading, _details, _next, _warning, _place })
            card.Add(line);
        // On its own line: four buttons do not fit beside each other in a small window
        _name.Margin = new Padding(0, 6, 0, 2);
        card.Add(_name);
        var buttons = card.Add(new Row((_open, false), (_log, false), (_hide, false)));
        buttons.Margin = new Padding(0, 6, 0, 0);
        Controls.Add(card);
        _name.Click += (_, _) => { foreach (var folder in _toName) NameFolder?.Invoke(folder); };
        _open.Click += (_, _) => { foreach (var folder in _folders) OpenFolders?.Invoke(folder); };
        _log.Click += (_, _) => { if (_logFile != null) ShowLog?.Invoke(_logFile); };
        _hide.Click += (_, _) => Visible = false;
    }

    private static Label Line(Font font) => new() { AutoSize = true, UseMnemonic = false, Font = font, ForeColor = Theme.Ink, Margin = new Padding(0, 0, 0, 3) };

    /// <param name="log">The run's log file; a folder of logs (after a queue run) opens the list instead.</param>
    /// <param name="next">What to do now: "Put in disc 2, then press Rip CD."</param>
    public void Show(RipSummary summary, string name, TimeSpan took, bool failed, IReadOnlyList<string> folders, string? log, string? next = null, IReadOnlyList<string>? toName = null)
    {
        _toName = toName ?? Array.Empty<string>();
        _name.Visible = _toName.Count > 0;
        _next.Text = next ?? "";
        _next.Visible = next != null;
        _heading.Text = $"{(failed ? "\u2717" : "\u2713")}  {summary.Heading(name, failed)}";
        _heading.ForeColor = failed ? Theme.Bad : Theme.Good;
        _details.Text = summary.Details(took);
        _warning.Text = string.Join(" ", new[] { summary.Problem, summary.Warning }.Where(t => t != null));
        _warning.Visible = _warning.Text.Length > 0;
        _warning.ForeColor = Theme.Bad;
        _folders = folders.Where(Directory.Exists).ToList();
        _place.Text = (failed && _folders.Count > 0 ? "Left over: " : "") + string.Join(Environment.NewLine, _folders);
        _place.ForeColor = Theme.Muted;
        _place.Visible = _open.Visible = _folders.Count > 0;
        _open.Text = _folders.Count > 1 ? $"Open {_folders.Count} folders" : "Open folder";
        _logFile = log;
        _log.Visible = log != null;
        _log.Text = log?.EndsWith(".log", StringComparison.OrdinalIgnoreCase) == false ? "Show logs" : "Show log";
        Visible = true;
    }

    /// <summary>Lets the text wrap inside the box.</summary>
    public void FitTo(int width)
    {
        foreach (var line in new[] { _heading, _details, _next, _warning, _place })
            line.MaximumSize = new Size(Math.Max(100, width), 0);
    }
}
