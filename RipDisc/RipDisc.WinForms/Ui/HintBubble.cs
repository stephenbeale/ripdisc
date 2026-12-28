using System.Drawing.Drawing2D;

namespace RipDisc.WinForms.Ui;

/// <summary>
/// A short hint with an arrow to a control. It is part of the panel the control is in, so it scrolls
/// with it; a tooltip balloon is a window of its own and stays behind. It goes by itself, or on a click.
/// </summary>
internal sealed class HintBubble : Control
{
    private readonly Control _target;
    private readonly System.Windows.Forms.Timer _life = new() { Interval = 6000 };
    private bool _above;
    private int _tip;

    private HintBubble(Control target, string text)
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        SetStyle(ControlStyles.Selectable, false);
        _target = target;
        Text = text;
        Font = Theme.Body;
        BackColor = Theme.Accent;
        ForeColor = Theme.OnAccent;
        Cursor = Cursors.Hand;
        TabStop = false;
        AccessibleRole = AccessibleRole.HelpBalloon;
        AccessibleName = text;
        _life.Tick += (_, _) => Dispose();
        Click += (_, _) => Dispose();
    }

    /// <summary>Points to a control, in the scrolling panel around it or else in <paramref name="page"/>. Scroll first.</summary>
    public static void Show(Control target, string text, Control page)
    {
        Control host = page;
        for (var parent = target.Parent; parent != null && parent != page; parent = parent.Parent)
            if (parent is ScrollArea area)
            {
                host = area;
                break;
            }
        foreach (var old in All(page).ToList())
            old.Dispose();

        var bubble = new HintBubble(target, text);
        host.Controls.Add(bubble);
        bubble.Place();
        bubble.BringToFront();
        host.Layout += bubble.HostChanged;
        bubble.Disposed += (_, _) => host.Layout -= bubble.HostChanged;
        bubble._life.Start();
    }

    private static IEnumerable<HintBubble> All(Control inside) =>
        inside.Controls.Cast<Control>().SelectMany(c => c is HintBubble bubble ? new[] { bubble } : All(c));

    // A box above it was opened or closed, or the window changed size
    private void HostChanged(object? sender, LayoutEventArgs e)
    {
        if (e.AffectedControl != this && IsHandleCreated)
            BeginInvoke(() =>
            {
                if (IsDisposed)
                    return;
                if (_target.Visible)
                    Place();
                else
                    Dispose();
            });
    }

    // Under the control, or over it when there is no room below
    private void Place()
    {
        if (Parent is not { } host)
            return;
        var at = host.RectangleToClient(_target.RectangleToScreen(_target.ClientRectangle));
        int arrow = LogicalToDeviceUnits(9), pad = LogicalToDeviceUnits(11);
        var text = TextRenderer.MeasureText(Text, Font, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        var size = new Size(text.Width + 2 * pad, text.Height + pad + arrow);
        var tip = at.Left + Math.Min(at.Width / 2, LogicalToDeviceUnits(40));
        var left = Math.Max(0, Math.Min(tip - LogicalToDeviceUnits(28), host.ClientSize.Width - size.Width));
        _above = at.Bottom + size.Height > host.ClientSize.Height;
        _tip = tip - left;
        Bounds = new Rectangle(new Point(left, _above ? at.Top - size.Height : at.Bottom), size);
        using var outline = Outline();
        Region?.Dispose();
        Region = new Region(outline);
        Invalidate();
    }

    private GraphicsPath Outline()
    {
        int arrow = LogicalToDeviceUnits(9);
        var box = new RectangleF(0, _above ? 0 : arrow, Width, Height - arrow);
        var path = Theme.Rounded(box, LogicalToDeviceUnits(6));
        path.FillMode = FillMode.Winding;
        path.AddPolygon(_above
            ? new[] { new PointF(_tip + arrow, box.Bottom - 1), new PointF(_tip, Height), new PointF(_tip - arrow, box.Bottom - 1) }
            : new[] { new PointF(_tip - arrow, box.Top + 1), new PointF(_tip, 0), new PointF(_tip + arrow, box.Top + 1) });
        return path;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var arrow = LogicalToDeviceUnits(9);
        e.Graphics.Clear(BackColor);
        TextRenderer.DrawText(e.Graphics, Text, Font, new Rectangle(0, _above ? 0 : arrow, Width, Height - arrow), ForeColor,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _life.Dispose();
            Region?.Dispose();
        }
        base.Dispose(disposing);
    }
}
