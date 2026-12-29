using System.ComponentModel;
using System.Drawing.Drawing2D;

namespace RipDisc.WinForms.Ui;

/// <summary>A white rounded box with a heading, holding rows of fields one under another.</summary>
internal sealed class Card : TableLayoutPanel
{
    private readonly CardHeader? _header;
    private readonly TableLayoutPanel? _body;

    /// <summary>The user opened or closed the box.</summary>
    public event EventHandler? Toggled;

    /// <summary>A box that can be closed to its heading, which then says what is in it.</summary>
    public Card(string heading, Func<string> summary) : this()
    {
        _header = new CardHeader(heading, summary) { Anchor = AnchorStyles.Left | AnchorStyles.Right };
        Add(_header);
        var body = new TableLayoutPanel
        {
            ColumnCount = 1, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, BackColor = Theme.Card,
            Margin = Padding.Empty, Anchor = AnchorStyles.Left | AnchorStyles.Right
        };
        LayoutOnce.HoldBack(body);
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        Add(body);
        _body = body;
        _header.Click += (_, _) =>
        {
            Open = !Open;
            Toggled?.Invoke(this, EventArgs.Empty);
        };
    }

    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public bool Open
    {
        get => _header?.Open ?? true;
        set
        {
            if (_header == null || _body == null || _header.Open == value)
                return;
            _header.Open = value;
            _body.Visible = value;
        }
    }

    /// <summary>Something the heading may mention has changed.</summary>
    public void RefreshSummary() => _header?.RefreshSummary();

    public Card(string? heading = null)
    {
        LayoutOnce.HoldBack(this);
        SetStyle(ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint, true);
        ColumnCount = 1;
        ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        BackColor = Theme.Card;
        Padding = new Padding(14, 10, 14, 12);
        Margin = new Padding(0, 0, 0, 10);
        if (heading != null)
            Add(new Label { Text = heading, AutoSize = true, Font = Theme.Heading, ForeColor = Theme.Ink, Margin = new Padding(0, 0, 0, 4) });
    }

    public T Add<T>(T control) where T : Control
    {
        if (_body != null)
        {
            _body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _body.Controls.Add(control, 0, _body.RowCount++);
            return control;
        }
        RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(control, 0, RowCount++);
        return control;
    }

    /// <summary>A small caption with its control below, filling the card's width.</summary>
    public T AddField<T>(string caption, T control) where T : Control
    {
        Add(Caption(caption));
        control.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        control.Margin = new Padding(0, 0, 0, 4);
        return Add(control);
    }

    public static Label Caption(string text) => new()
    {
        Text = text, AutoSize = true, Font = Theme.Small, ForeColor = Theme.Muted, Margin = new Padding(0, 4, 0, 2)
    };

    protected override void OnPaintBackground(PaintEventArgs e)
    {
        e.Graphics.Clear(Parent?.BackColor ?? Theme.Window);
        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        using var path = Theme.Rounded(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), LogicalToDeviceUnits(8));
        using var fill = new SolidBrush(BackColor);
        using var pen = new Pen(Theme.Border);
        e.Graphics.FillPath(fill, path);
        e.Graphics.DrawPath(pen, path);
    }
}

/// <summary>The heading of a box that opens and closes: click it, or press Space or Enter.</summary>
internal sealed class CardHeader : Button
{
    private readonly Func<string> _summary;
    private bool _open = true, _hover;

    public CardHeader(string heading, Func<string> summary)
    {
        _summary = summary;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        Text = heading;
        Font = Theme.Heading;
        UseMnemonic = false;
        Cursor = Cursors.Hand;
        AutoSize = true;
        Margin = new Padding(0, 0, 0, 2);
        RefreshSummary();
    }

    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public bool Open
    {
        get => _open;
        set
        {
            _open = value;
            RefreshSummary();
        }
    }

    public void RefreshSummary()
    {
        AccessibleName = _open ? $"{Text}, open" : $"{Text}, closed: {_summary()}";
        Invalidate();
    }

    public override Size GetPreferredSize(Size proposedSize)
    {
        var text = TextRenderer.MeasureText(Text, Font, Size.Empty, TextFormatFlags.NoPadding);
        return new Size(text.Width + LogicalToDeviceUnits(34), Math.Max(text.Height, LogicalToDeviceUnits(22)) + LogicalToDeviceUnits(4));
    }

    protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(Parent?.BackColor ?? Theme.Card);
        const TextFormatFlags flags = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter;
        // The circle with its arrow, and on hover what a click does
        var circle = LogicalToDeviceUnits(22);
        var right = Width - circle - LogicalToDeviceUnits(8);
        if (_hover)
        {
            var action = _open ? "Collapse" : "Expand";
            var width = TextRenderer.MeasureText(g, action, Theme.Small, Size.Empty, flags).Width;
            TextRenderer.DrawText(g, action, Theme.Small, new Rectangle(right - width, LogicalToDeviceUnits(1), width, Height), Theme.Ink, flags);
            right -= width + LogicalToDeviceUnits(8);
        }
        TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 0, Math.Max(0, right), Height), Theme.Ink, flags);
        if (!_open)
        {
            var left = TextRenderer.MeasureText(g, Text, Font, Size.Empty, flags).Width + LogicalToDeviceUnits(12);
            TextRenderer.DrawText(g, _summary(), Theme.Small, new Rectangle(left, LogicalToDeviceUnits(1), Math.Max(0, right - left), Height), Theme.Muted, flags | TextFormatFlags.EndEllipsis);
        }

        g.SmoothingMode = SmoothingMode.AntiAlias;
        var ring = new RectangleF(Width - circle - 1, (Height - circle) / 2f, circle, circle);
        using (var fill = new SolidBrush(_hover ? Theme.Window : Theme.Card))
            g.FillEllipse(fill, ring);
        using (var edge = new Pen(_hover ? Theme.Ink : Theme.Muted, LogicalToDeviceUnits(1)))
            g.DrawEllipse(edge, ring);
        // Down when open, left when closed
        float s = LogicalToDeviceUnits(4), x = ring.X + ring.Width / 2, y = ring.Y + ring.Height / 2;
        using var pen = new Pen(_hover ? Theme.Ink : Theme.Muted, LogicalToDeviceUnits(2)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
        g.DrawLines(pen, _open
            ? new[] { new PointF(x - s, y - s / 2), new PointF(x, y + s / 2), new PointF(x + s, y - s / 2) }
            : new[] { new PointF(x + s / 2, y - s), new PointF(x - s / 2, y), new PointF(x + s / 2, y + s) });
        if (Focused && ShowFocusCues)
            ControlPaint.DrawFocusRectangle(g, ClientRectangle);
    }
}

/// <summary>Several controls side by side; "stretch" columns share the spare width.</summary>
internal sealed class Row : TableLayoutPanel
{
    public Row(params (Control Control, bool Stretch)[] cells)
    {
        LayoutOnce.HoldBack(this);
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        BackColor = Color.Transparent;
        Margin = Padding.Empty;
        RowCount = 1;
        RowStyles.Add(new RowStyle(SizeType.AutoSize));
        ColumnCount = cells.Length;
        for (var i = 0; i < cells.Length; i++)
        {
            var (control, stretch) = cells[i];
            ColumnStyles.Add(stretch ? new ColumnStyle(SizeType.Percent, 100) : new ColumnStyle(SizeType.AutoSize));
            control.Anchor = stretch ? AnchorStyles.Left | AnchorStyles.Right : AnchorStyles.Left;
            control.Margin = new Padding(i == 0 ? 0 : 6, 2, 0, 2);
            Controls.Add(control, i, 0);
        }
    }
}

/// <summary>A flat rounded button. Primary: the yellow one that starts things.</summary>
internal class FlatButton : Button
{
    private bool _hover, _down;

    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public bool Primary { get; init; }

    private int? _progress;

    /// <summary>Fills the button from the left, 0-1000, while its work runs; null for a plain button.</summary>
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public int? Progress
    {
        get => _progress;
        set
        {
            if (_progress == value)
                return;
            _progress = value;
            Invalidate();
        }
    }

    public FlatButton()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Font = Theme.Body;
        Padding = new Padding(10, 4, 10, 4);
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
    }

    public override Size GetPreferredSize(Size proposed)
    {
        var text = TextRenderer.MeasureText(Text, Font);
        var size = new Size(text.Width + Padding.Horizontal, text.Height + Padding.Vertical + LogicalToDeviceUnits(2));
        return new Size(Math.Max(size.Width, MinimumSize.Width), Math.Max(size.Height, MinimumSize.Height));
    }

    protected override void OnMouseEnter(EventArgs e) { _hover = true; base.OnMouseEnter(e); Invalidate(); }
    protected override void OnMouseLeave(EventArgs e) { _hover = _down = false; base.OnMouseLeave(e); Invalidate(); }
    protected override void OnMouseDown(MouseEventArgs e) { _down = e.Button == MouseButtons.Left; base.OnMouseDown(e); Invalidate(); }
    protected override void OnMouseUp(MouseEventArgs e) { _down = false; base.OnMouseUp(e); Invalidate(); }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(Parent is { } p && p.BackColor.A == 255 ? p.BackColor : SolidBehind());
        g.SmoothingMode = SmoothingMode.AntiAlias;
        var back = !Enabled ? Theme.Now.ButtonOff
            : Primary ? (_down ? Theme.AccentDown : _hover ? Theme.AccentHover : Theme.Accent)
            : _down ? Theme.Now.ButtonDown : _hover ? Theme.Now.ButtonHover : Theme.Now.Button;
        using var path = Theme.Rounded(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), LogicalToDeviceUnits(5));
        using (var fill = new SolidBrush(back))
            g.FillPath(fill, path);
        if (_progress is > 0 and var done)
        {
            // Clipped to a plain rectangle, so the button's own round corners stay
            var state = g.Save();
            g.SetClip(new RectangleF(0, 0, Width * Math.Min(done, 1000) / 1000f, Height));
            using var bar = new SolidBrush(Theme.Accent);
            g.FillPath(bar, path);
            g.Restore(state);
        }
        if (!Primary || !Enabled)
        {
            using var pen = new Pen(Enabled ? Theme.Now.ButtonEdge : Theme.Border);
            g.DrawPath(pen, path);
        }
        const TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.PreserveGraphicsClipping;
        TextRenderer.DrawText(g, Text, Font, ClientRectangle, Primary && Enabled ? Theme.OnAccent : Enabled || _progress != null ? Theme.Ink : Theme.Now.TextOff, flags);
        if (_progress is > 0 and var filled && Theme.Dark)
        {
            // Dark text where the yellow has come
            var state = g.Save();
            g.SetClip(new RectangleF(0, 0, Width * Math.Min(filled, 1000) / 1000f, Height));
            using (var bar = new SolidBrush(Theme.Accent))
                g.FillPath(bar, path);
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, Theme.OnAccent, flags);
            g.Restore(state);
        }
        if (Focused && ShowFocusCues)
        {
            using var focus = new Pen(Theme.Ink, LogicalToDeviceUnits(1)) { DashStyle = DashStyle.Dot };
            var inset = LogicalToDeviceUnits(3);
            using var ring = Theme.Rounded(new RectangleF(inset, inset, Width - 2 * inset - 1, Height - 2 * inset - 1), LogicalToDeviceUnits(3));
            g.DrawPath(focus, ring);
        }
    }

    private Color SolidBehind()
    {
        for (var c = Parent; c != null; c = c.Parent)
            if (c.BackColor.A == 255)
                return c.BackColor;
        return Theme.Window;
    }
}

/// <summary>A slim rounded progress bar. Value runs 0-1000.</summary>
internal sealed class SlimProgress : Control
{
    private int _value;

    public SlimProgress()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        SetStyle(ControlStyles.Selectable, false);
        Height = 10;
        AccessibleRole = AccessibleRole.ProgressBar;
    }

    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public int Value
    {
        get => _value;
        set
        {
            _value = Math.Clamp(value, 0, 1000);
            AccessibleDescription = $"{_value / 10}%";
            Invalidate();
        }
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        e.Graphics.Clear(Theme.Card);
        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        var full = new RectangleF(0, 0, Width - 1, Height - 1);
        using (var track = Theme.Rounded(full, full.Height / 2))
        using (var brush = new SolidBrush(Theme.Now.Track))
            e.Graphics.FillPath(brush, track);
        if (_value == 0)
            return;
        var width = Math.Max(full.Height, full.Width * _value / 1000f);
        using var done = Theme.Rounded(new RectangleF(0, 0, width, full.Height), full.Height / 2);
        using var accent = new SolidBrush(Theme.Accent);
        using var edge = new Pen(Theme.AccentDown);
        e.Graphics.FillPath(accent, done);
        e.Graphics.DrawPath(edge, done);
    }
}
