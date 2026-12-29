using System.ComponentModel;
using System.Drawing.Drawing2D;

namespace RipDisc.WinForms.Ui;

/// <summary>"DVD / Blu-ray | Music CD" at the top of a tab's options: what the tab rips.</summary>
internal sealed class KindSwitch : TableLayoutPanel
{
    private readonly ToolTip _tips = new();

    /// <summary>The user wants the other kind.</summary>
    public event EventHandler? OtherWanted;

    public KindSwitch(bool music)
    {
        ColumnCount = 2;
        RowCount = 1;
        Dock = DockStyle.Fill;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        BackColor = Theme.Window;
        Margin = new Padding(0, 0, 0, 8);
        AccessibleName = "What this tab rips";
        ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        foreach (var (text, isMusic) in new[] { ("DVD / Blu-ray", false), ("Music CD", true) })
        {
            var half = new Half { Text = text, Checked = isMusic == music, IsLeft = !isMusic, Dock = DockStyle.Fill, Margin = Padding.Empty };
            if (!half.Checked)
            {
                half.Click += (_, _) => OtherWanted?.Invoke(this, EventArgs.Empty);
                _tips.SetToolTip(half, isMusic ? "Rip a music CD, audiobook or course. While this tab rips, that opens a new tab"
                    : "Rip a DVD or Blu-ray. While this tab rips, that opens a new tab");
            }
            Controls.Add(half);
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            _tips.Dispose();
        base.Dispose(disposing);
    }

    // A radio button that never changes by itself: the window swaps the whole form instead
    private sealed class Half : RadioButton
    {
        private bool _hover;

        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public bool IsLeft { get; init; }

        public Half()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            AutoCheck = false;
            AutoSize = true;
            Font = Theme.Body;
            Padding = new Padding(10, 5, 10, 5);
        }

        public override Size GetPreferredSize(Size proposed)
        {
            var text = TextRenderer.MeasureText(Text, Font);
            return new Size(text.Width + Padding.Horizontal, text.Height + Padding.Vertical + LogicalToDeviceUnits(2));
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; base.OnMouseEnter(e); Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; base.OnMouseLeave(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Theme.Window);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            // Each half draws the whole rounded box, half of it outside itself, so the middle is straight
            float width = Width * 2;
            using var path = Theme.Rounded(new RectangleF((IsLeft ? 0 : -Width) + 0.5f, 0.5f, width - 1.5f, Height - 1.5f), LogicalToDeviceUnits(5));
            using (var fill = new SolidBrush(Checked ? Theme.Now.ButtonDown : _hover ? Theme.Now.ButtonHover : Theme.Now.Button))
                g.FillPath(fill, path);
            using (var pen = new Pen(Theme.Now.ButtonEdge))
            {
                g.DrawPath(pen, path);
                if (IsLeft)
                    g.DrawLine(pen, Width - 1, 0, Width - 1, Height);
            }
            if (Checked)
            {
                var bar = LogicalToDeviceUnits(3);
                g.SetClip(path);
                using var accent = new SolidBrush(Theme.Accent);
                g.FillRectangle(accent, 0, Height - bar - 1, Width, bar);
                g.ResetClip();
            }
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, Checked ? Theme.Ink : Theme.Muted,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
            if (Focused && ShowFocusCues)
                ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(ClientRectangle, -LogicalToDeviceUnits(4), -LogicalToDeviceUnits(4)));
        }
    }
}
