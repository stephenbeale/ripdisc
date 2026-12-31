using RipDisc.Core;
using System.Drawing.Drawing2D;

namespace RipDisc.WinForms.Ui;

/// <summary>One tab: its session and the control that shows it.</summary>
internal sealed class SessionTab
{
    public required int Number { get; init; }
    public required ITabSession Session { get; set; }
    public Control Content => (Control)Session;

    /// <summary>The form of the other kind of disc, kept as it was when the user switched away from it.</summary>
    public ITabSession? Spare { get; set; }
}

/// <summary>
/// The dark bar along the top: a tab per rip, "+" for a new one, and Dark / Settings / Logs / Help / About at the
/// right. Long names shrink to fit, so any number stays reachable (the tooltip has the full name).
/// </summary>
internal sealed class TabStrip : Control
{
    private readonly List<SessionTab> _tabs = new();
    private readonly ToolTip _tip = new();
    private SessionTab? _selected;
    private (int Index, bool Close) _hover = (-1, false);
    private string _tipText = "";

    private const int Plus = -2, Settings = -3, About = -4, Logs = -5, Look = -6, Help = -7;

    public event Action<SessionTab?>? SelectedChanged;
    public event Action<SessionTab>? CloseRequested;
    public event Action? NewTabRequested;
    public event Action? SettingsRequested;
    public event Action? LogsRequested;
    public event Action? HelpWanted;
    public event Action? AboutRequested;
    public event Action? LookRequested;
    public event Action<SessionTab, Point>? MenuRequested;

    public TabStrip()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        SetStyle(ControlStyles.Selectable, false);
        Dock = DockStyle.Top;
        Height = 42;
        Font = Theme.Body;
        AccessibleRole = AccessibleRole.PageTabList;
        AccessibleName = "Rips";
    }

    public IReadOnlyList<SessionTab> Tabs => _tabs;

    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public SessionTab? Selected
    {
        get => _selected;
        set
        {
            if (_selected == value)
                return;
            _selected = value;
            Invalidate();
            SelectedChanged?.Invoke(value);
        }
    }

    public void Add(SessionTab tab)
    {
        _tabs.Add(tab);
        Selected = tab;
        Invalidate();
    }

    public void Remove(SessionTab tab)
    {
        var index = _tabs.IndexOf(tab);
        if (index < 0)
            return;
        _tabs.RemoveAt(index);
        _hover = (-1, false);
        if (_selected == tab)
            Selected = _tabs.Count == 0 ? null : _tabs[Math.Max(0, index - 1)];
        Invalidate();
    }

    public void SelectNext(int step)
    {
        if (_selected != null && _tabs.Count > 1)
            Selected = _tabs[(_tabs.IndexOf(_selected) + step + _tabs.Count) % _tabs.Count];
    }

    /// <summary>The only tab cannot be closed; closing the window is how to leave.</summary>
    public bool CanClose => _tabs.Count > 1;

    private int S(int logical) => LogicalToDeviceUnits(logical);
    private int RightButtons => S(322);

    private int[] _widths = Array.Empty<int>();
    private string _widthsFor = "";

    // As wide as each name needs. While a rip runs its percentage changes, so room for the longest is kept
    private int[] Widths()
    {
        var names = _tabs.Select(t => TabWidths.Room(t.Session.Caption)).ToList();
        var key = $"{Width}|{DeviceDpi}|{string.Join('\n', names)}";
        if (key == _widthsFor)
            return _widths;
        const TextFormatFlags flags = TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
        // Bold, as when it is in front, and with its cross: picking a tab does not move the others
        var wanted = names.Select(n => Math.Clamp(TextRenderer.MeasureText(n, Theme.Strong, new Size(int.MaxValue, int.MaxValue), flags).Width + S(40), S(90), S(260))).ToArray();
        _widthsFor = key;
        return _widths = TabWidths.Fit(wanted, Width - S(10) - S(40) - RightButtons, S(30));
    }

    private Rectangle TabRect(int i) => new(S(10) + Widths().Take(i).Sum(), S(7), Widths()[i] - S(2), Height - S(7));
    private Rectangle PlusRect => new(S(14) + Widths().Sum(), S(11), S(26), S(26));
    private Rectangle LookRect => new(Width - RightButtons, S(9), S(56), S(26));
    private Rectangle SettingsRect => new(Width - S(262), S(9), S(80), S(26));
    private Rectangle LogsRect => new(Width - S(180), S(9), S(54), S(26));
    private Rectangle HelpRect => new(Width - S(124), S(9), S(54), S(26));
    private Rectangle AboutRect => new(Width - S(68), S(9), S(60), S(26));
    private Rectangle CloseRect(Rectangle tab) => new(tab.Right - S(24), tab.Top + (tab.Height - S(18)) / 2, S(18), S(18));
    // A very narrow tab has no room for a cross beside its name
    private bool ShowsClose(Rectangle tab) => CanClose && tab.Width >= S(80);

    private (int Index, bool Close) HitTest(Point p)
    {
        for (var i = 0; i < _tabs.Count; i++)
        {
            var rect = TabRect(i);
            if (rect.Contains(p))
                return (i, ShowsClose(rect) && CloseRect(rect).Contains(p));
        }
        return PlusRect.Contains(p) ? (Plus, false) : SettingsRect.Contains(p) ? (Settings, false) : LogsRect.Contains(p) ? (Logs, false) : HelpRect.Contains(p) ? (Help, false) : AboutRect.Contains(p) ? (About, false) : LookRect.Contains(p) ? (Look, false) : (-1, false);
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        var hit = HitTest(e.Location);
        if (hit == _hover)
            return;
        _hover = hit;
        var text = hit.Index switch
        {
            Plus => "New tab (Ctrl+T)",
            Logs => "Logs of recent rips",
            Help => "Search for anything the app can do (F1)",
            Look => Theme.Dark ? "Switch to the light look" : "Switch to the dark look",
            >= 0 when hit.Close => "Close tab (Ctrl+W)",
            >= 0 => $"{_tabs[hit.Index].Session.Caption}\n{_tabs[hit.Index].Session.Status}",
            _ => ""
        };
        if (text != _tipText)
            _tip.SetToolTip(this, _tipText = text);
        Invalidate();
    }

    protected override void OnMouseLeave(EventArgs e)
    {
        base.OnMouseLeave(e);
        _hover = (-1, false);
        Invalidate();
    }

    protected override void OnMouseUp(MouseEventArgs e)
    {
        base.OnMouseUp(e);
        var (index, close) = HitTest(e.Location);
        if (index >= 0)
        {
            var tab = _tabs[index];
            if (e.Button == MouseButtons.Middle || (e.Button == MouseButtons.Left && close))
                CloseRequested?.Invoke(tab);
            else if (e.Button == MouseButtons.Right)
                MenuRequested?.Invoke(tab, e.Location);
            return;
        }
        if (e.Button != MouseButtons.Left)
            return;
        if (index == Plus) NewTabRequested?.Invoke();
        else if (index == Settings) SettingsRequested?.Invoke();
        else if (index == Logs) LogsRequested?.Invoke();
        else if (index == Help) HelpWanted?.Invoke();
        else if (index == About) AboutRequested?.Invoke();
        else if (index == Look) LookRequested?.Invoke();
    }

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        var (index, close) = HitTest(e.Location);
        if (index >= 0 && !close && e.Button == MouseButtons.Left)
            Selected = _tabs[index];
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(Theme.Bar);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        for (var i = 0; i < _tabs.Count; i++)
            DrawTab(g, i);

        DrawButton(g, LookRect, Theme.Dark ? "Light" : "Dark", _hover.Index == Look);
        DrawButton(g, SettingsRect, "Settings", _hover.Index == Settings);
        DrawButton(g, LogsRect, "Logs", _hover.Index == Logs);
        DrawButton(g, HelpRect, "Help", _hover.Index == Help);
        DrawButton(g, AboutRect, "About", _hover.Index == About);
        var plus = PlusRect;
        DrawButton(g, plus, "", _hover.Index == Plus);
        using var pen = new Pen(Color.White, S(1) + 0.5f);
        var (cx, cy, arm) = (plus.X + plus.Width / 2f, plus.Y + plus.Height / 2f, S(5));
        g.DrawLine(pen, cx - arm, cy, cx + arm, cy);
        g.DrawLine(pen, cx, cy - arm, cx, cy + arm);
    }

    private void DrawButton(Graphics g, Rectangle rect, string text, bool hover)
    {
        if (hover)
        {
            using var path = Theme.Rounded(rect, S(5));
            using var fill = new SolidBrush(Color.FromArgb(62, 62, 66));
            g.FillPath(fill, path);
        }
        TextRenderer.DrawText(g, text, Theme.Small, rect, Color.FromArgb(222, 222, 220), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }

    private void DrawTab(Graphics g, int index)
    {
        var tab = _tabs[index];
        var rect = TabRect(index);
        var selected = tab == _selected;
        var hover = _hover.Index == index;
        if (selected || hover)
        {
            var state = g.Save();
            g.SetClip(rect);
            // Taller than the clip, so only the top corners are round
            using var path = Theme.Rounded(new RectangleF(rect.X, rect.Y, rect.Width - 1, rect.Height + S(12)), S(7));
            using var fill = new SolidBrush(selected ? Theme.Window : Color.FromArgb(54, 54, 58));
            g.FillPath(fill, path);
            g.Restore(state);
        }

        var caption = tab.Session.Caption;
        var colour = (caption.Length > 0 ? caption[0] : ' ') switch
        {
            '\u2713' => selected ? Theme.Good : Theme.LogGood,
            '\u2717' => selected ? Theme.Bad : Theme.LogBad,
            _ => selected ? Theme.Ink : Color.FromArgb(206, 206, 204)
        };
        var showClose = ShowsClose(rect) && (selected || hover);
        var text = new Rectangle(rect.X + S(10), rect.Y, rect.Width - S(16) - (showClose ? S(20) : 0), rect.Height);
        var font = selected ? Theme.Strong : Theme.Body;
        const TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
        // Measured without the ellipsis flag, which gives the shortened width
        int WidthOf(string s) => TextRenderer.MeasureText(g, s, font, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width;
        // A long name is shortened before its season and disc, which tell the tabs apart
        var detail = tab.Session.CaptionDetail;
        var detailWidth = detail.Length > 0 && caption.EndsWith(detail, StringComparison.Ordinal) ? WidthOf(detail) : 0;
        if (detailWidth > 0 && text.Width - detailWidth > S(24) && WidthOf(caption) > text.Width)
        {
            var end = new Rectangle(text.Right - detailWidth, text.Y, detailWidth, text.Height);
            TextRenderer.DrawText(g, detail, font, end, colour, flags);
            text.Width -= detailWidth;
            caption = caption[..^detail.Length].TrimEnd();
        }
        TextRenderer.DrawText(g, caption, font, text, colour, flags);
        if (!showClose)
            return;
        var box = CloseRect(rect);
        if (hover && _hover.Close)
        {
            using var path = Theme.Rounded(box, S(4));
            using var fill = new SolidBrush(selected ? Theme.Now.CloseHover : Color.FromArgb(84, 84, 88));
            g.FillPath(fill, path);
        }
        box.Inflate(-S(5), -S(5));
        using var pen = new Pen(selected ? Theme.Muted : Color.FromArgb(206, 206, 204), S(1) + 0.4f);
        g.DrawLine(pen, box.Left, box.Top, box.Right, box.Bottom);
        g.DrawLine(pen, box.Left, box.Bottom, box.Right, box.Top);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            _tip.Dispose();
        base.Dispose(disposing);
    }
}
