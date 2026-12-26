using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using RipDisc.Core;

namespace RipDisc.WinForms.Ui;

/// <summary>
/// The activity log: a time beside each line, steps as headings, few colours. What MakeMKV and
/// HandBrake print themselves is hidden until asked for (warnings and errors in it always show).
/// </summary>
internal sealed class LogView : UserControl
{
    private const int MaxEntries = 20_000;
    private sealed record Entry(DateTime Time, string Text, MessageKind Kind, bool FromTool);

    private static readonly Regex Step = new(@"^\[STEP (\d+)/(\d+)\]\s*(.*)$", RegexOptions.Compiled);
    private static readonly Regex Section = new(@"^-{2,}\s*(.+?)\s*-{2,}$", RegexOptions.Compiled);
    // The pipeline uses Warning for plain "doing this now" lines too; only these are real ones
    private static readonly Regex RealWarning = new(
        @"^\s*!|\bwarning\b|incomplete|not saved|failed|already (exists|holds)|cancel|stopped|aborted|not found|could not|too old|retrying|burned in", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex ToolProblem = new(@"\berror\b|\bfailed\b|\bfailure\b|corrupt", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    private readonly List<Entry> _entries = new();
    private readonly RichTextBox _box = new()
    {
        Dock = DockStyle.Fill, ReadOnly = true, BackColor = Theme.LogBack, ForeColor = Theme.LogText, Font = Theme.Mono,
        WordWrap = true, BorderStyle = BorderStyle.None, DetectUrls = false, HideSelection = true, AccessibleName = "Activity log"
    };
    private readonly CheckBox _details = new()
    {
        Text = "Show tool output", AutoSize = true, ForeColor = Theme.LogDim, Font = Theme.Small,
        BackColor = Theme.LogBack, Margin = new Padding(0, 5, 10, 0)
    };
    private bool _lastBlank = true;
    private bool _following = true;
    // Resizing and new text raise scroll events too
    private bool UserIsScrolling => _box.Focused || _box.ClientRectangle.Contains(_box.PointToClient(MousePosition)) || MouseButtons != MouseButtons.None;

    public LogView(bool toolOutputToggle = true)
    {
        SetStyle(ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer, true);
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = Theme.LogBack;
        Padding = new Padding(14, 8, 6, 10);

        var copy = new LinkLabel
        {
            Text = "Copy", AutoSize = true, Font = Theme.Small, LinkColor = Theme.LogDim, ActiveLinkColor = Theme.LogText,
            LinkBehavior = LinkBehavior.HoverUnderline, BackColor = Theme.LogBack, Margin = new Padding(0, 6, 8, 0)
        };
        copy.LinkClicked += (_, _) => CopyAll();
        var title = new Label { Text = "Activity", AutoSize = true, Font = Theme.Heading, ForeColor = Theme.LogText, BackColor = Theme.LogBack, Margin = new Padding(0, 2, 0, 0) };
        var top = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, RowCount = 1, BackColor = Theme.LogBack, Padding = new Padding(0, 0, 0, 6) };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        top.Controls.Add(title, 0, 0);
        if (toolOutputToggle)
            {
            top.Controls.Add(_details, 1, 0);
            new ToolTip().SetToolTip(_details, "Everything MakeMKV and HandBrake print. Errors in it always show.");
        }
        top.Controls.Add(copy, 2, 0);
        _details.CheckedChanged += (_, _) => Redraw();
        Controls.Add(_box);
        Controls.Add(top);
        // The progress box appearing makes the log shorter: keep the newest line in view
        _box.VScroll += (_, _) => { if (UserIsScrolling) _following = AtBottom(); };
        _box.SizeChanged += (_, _) =>
        {
            // Afterwards, once the text has wrapped to its new width
            if (_following && _box.IsHandleCreated)
                _box.BeginInvoke(ScrollToEnd);
        };
        ResumeLayout(false);
        PerformLayout();
    }

    /// <summary>The app's own lines. A leading newline asks for a gap above.</summary>
    public void Append(string message, MessageKind kind) => Add(message, kind, fromTool: false);

    /// <summary>A line printed by MakeMKV or HandBrake.</summary>
    public void AppendTool(string line) => Add(line, MessageKind.Detail, fromTool: true);

    public void Clear()
    {
        _entries.Clear();
        _box.Clear();
        _lastBlank = true;
    }

    private void Add(string message, MessageKind kind, bool fromTool)
    {
        foreach (var line in message.TrimEnd('\r', '\n').Replace("\r\n", "\n").Split('\n'))
        {
            var entry = new Entry(DateTime.Now, line.TrimEnd(), kind, fromTool);
            _entries.Add(entry);
            Draw(entry, scroll: true);
        }
        if (_entries.Count > MaxEntries)
        {
            _entries.RemoveRange(0, MaxEntries / 2);
            Redraw();
        }
    }

    private void Draw(Entry entry, bool scroll)
    {
        var text = entry.Text;
        var problem = entry.FromTool && ToolProblem.IsMatch(text);
        if (entry.FromTool && !_details.Checked && !problem)
            return;
        // Rulers of ==== only suit a console
        if (text.Length > 0 && text.Trim('=', '-', ' ').Length == 0)
            text = "";
        if (text.Length == 0)
        {
            if (!_lastBlank)
                Put(Environment.NewLine, Theme.LogText);
            _lastBlank = true;
            return;
        }

        var follow = scroll && _following;
        var time = entry.Time.ToString("HH:mm:ss") + "  ";
        if (Step.Match(text) is { Success: true } step)
        {
            Gap();
            Put(time, Theme.LogTime);
            Put($"STEP {step.Groups[1].Value} OF {step.Groups[2].Value}", Theme.Accent, bold: true);
            Put($"  {step.Groups[3].Value}{Environment.NewLine}", Theme.LogText, bold: true);
        }
        else if (Section.Match(text) is { Success: true } section)
        {
            Gap();
            Put(time, Theme.LogTime);
            Put(section.Groups[1].Value + Environment.NewLine, Theme.LogHeading, bold: true);
        }
        else
        {
            var (colour, mark) = entry.Kind switch
            {
                _ when problem => (Theme.LogWarn, ""),
                MessageKind.Header => (Theme.LogHeading, ""),
                MessageKind.Success => (Theme.LogGood, "\u2713 "),
                MessageKind.Error => (Theme.LogBad, "\u2717 "),
                MessageKind.Warning when RealWarning.IsMatch(text) => (Theme.LogWarn, ""),
                MessageKind.Detail => (Theme.LogDim, ""),
                _ => (Theme.LogText, "")
            };
            if (text.TrimStart().StartsWith('\u2713') || text.StartsWith("  "))
                mark = "";
            Put(time, Theme.LogTime);
            Put(mark + text + Environment.NewLine, colour);
        }
        _lastBlank = false;
        if (follow)
            ScrollToEnd();
    }

    private void Gap()
    {
        if (!_lastBlank)
            Put(Environment.NewLine, Theme.LogText);
    }

    private void Put(string text, Color colour, bool bold = false)
    {
        _box.SelectionStart = _box.TextLength;
        _box.SelectionLength = 0;
        // A wrapped line continues under its text, not under the time
        _box.SelectionHangingIndent = TextRenderer.MeasureText("00:00:00  ", Theme.Mono, Size.Empty, TextFormatFlags.NoPadding).Width;
        _box.SelectionColor = colour;
        _box.SelectionFont = bold ? Theme.MonoBold : Theme.Mono;
        _box.SelectedText = text;
    }

    private void Redraw()
    {
        if (_box.IsHandleCreated)
            SendMessage(_box.Handle, WM_SETREDRAW, 0, 0);
        try
        {
            _box.Clear();
            _lastBlank = true;
            foreach (var entry in _entries)
                Draw(entry, scroll: false);
        }
        finally
        {
            if (_box.IsHandleCreated)
                SendMessage(_box.Handle, WM_SETREDRAW, 1, 0);
        }
        ScrollToEnd();
        _box.Invalidate();
    }

    private void ScrollToEnd()
    {
        if (!_box.IsHandleCreated)
            return;
        SendMessage(_box.Handle, WM_VSCROLL, SB_BOTTOM, 0);
        _following = true;
    }

    // Reading back up the log is not interrupted by new lines
    private bool AtBottom()
    {
        if (!_box.IsHandleCreated)
            return true;
        var info = new ScrollInfo { Size = Marshal.SizeOf<ScrollInfo>(), Mask = 0x17 };
        if (!GetScrollInfo(_box.Handle, 1, ref info))
            return true;
        return info.Pos + (int)info.Page >= info.Max - LogicalToDeviceUnits(40);
    }

    private void CopyAll()
    {
        var text = string.Join(Environment.NewLine, _entries.Select(e => e.Text.Length == 0 ? "" : $"{e.Time:HH:mm:ss}  {e.Text}"));
        if (text.Length == 0)
            return;
        try { Clipboard.SetText(text); }
        catch (ExternalException) { } // another program holds the clipboard
    }

    protected override void OnPaintBackground(PaintEventArgs e)
    {
        e.Graphics.Clear(Parent?.BackColor ?? Theme.Window);
        e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        using var path = Theme.Rounded(new RectangleF(0, 0, Width - 1, Height - 1), LogicalToDeviceUnits(8));
        using var fill = new SolidBrush(Theme.LogBack);
        e.Graphics.FillPath(fill, path);
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        // The scroll bar in Windows' dark style, to match
        _box.HandleCreated += (_, _) => SetWindowTheme(_box.Handle, "DarkMode_Explorer", null);
        if (_box.IsHandleCreated)
            SetWindowTheme(_box.Handle, "DarkMode_Explorer", null);
    }

    private const int WM_SETREDRAW = 0x000B, WM_VSCROLL = 0x0115, SB_BOTTOM = 7;

    [StructLayout(LayoutKind.Sequential)]
    private struct ScrollInfo { public int Size; public uint Mask; public int Min; public int Max; public uint Page; public int Pos; public int TrackPos; }

    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr handle, int message, nint wParam, nint lParam);
    [DllImport("user32.dll")] private static extern bool GetScrollInfo(IntPtr handle, int bar, ref ScrollInfo info);
    [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)] private static extern int SetWindowTheme(IntPtr handle, string app, string? idList);
}
