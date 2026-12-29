using System.Runtime.InteropServices;
using RipDisc.Core;

namespace RipDisc.WinForms.Ui;

/// <summary>
/// Switches every open window between the light and the dark look, also while a rip runs.
/// .NET 8 has no dark mode of its own: the app's colours are swapped one by one, and Windows'
/// own parts (lists, boxes, scroll bars, title bar) are asked for their dark version.
/// </summary>
internal static class Looks
{
    public static void Set(bool dark)
    {
        var (from, to) = (Theme.Now, dark ? Palette.Dark : Palette.Light);
        if (from == to)
            return;
        Theme.Now = to;
        ToolStripManager.Renderer = dark ? new DarkMenus() : new ToolStripProfessionalRenderer();
        foreach (var form in Application.OpenForms.Cast<Form>().ToList())
        {
            Recolour(form, from, to);
            Dress(form);
            form.Invalidate(true);
        }
    }

    public static void Toggle()
    {
        Set(!Theme.Dark);
        AppSettings.Update(AppSettings.DefaultPath, s => s.DarkMode = Theme.Dark);
    }

    // Parents first: a control that only shows its parent's colour is right already then
    private static void Recolour(Control control, Palette from, Palette to)
    {
        var (back, text) = (from.Back(control.BackColor, to), from.Text(control.ForeColor, to));
        if (back != control.BackColor)
            control.BackColor = back;
        if (text != control.ForeColor)
            control.ForeColor = text;
        switch (control)
        {
            case LinkLabel link:
                link.LinkColor = from.Text(link.LinkColor, to);
                break;
            case ListView list:
                foreach (ListViewItem row in list.Items)
                    foreach (ListViewItem.ListViewSubItem cell in row.SubItems)
                        cell.ForeColor = from.Text(cell.ForeColor, to);
                break;
            case ToolStrip strip:
                foreach (ToolStripItem item in strip.Items)
                    item.ForeColor = from.Text(item.ForeColor, to);
                break;
        }
        foreach (Control child in control.Controls)
            Recolour(child, from, to);
    }

    /// <summary>Gives a window or control, and all in it now or later, the look of Windows' own parts.</summary>
    public static void Dress(Control control)
    {
        control.ControlAdded -= Added;
        control.ControlAdded += Added;
        control.HandleCreated -= HandleMade;
        control.HandleCreated += HandleMade;
        if (control is Form form)
        {
            if (Theme.Dark)
                form.ForeColor = Theme.Ink; // what labels without a colour of their own show
            else if (form.ForeColor.ToArgb() == Palette.Light.Ink.ToArgb())
                form.ResetForeColor();
        }
        if (control is TextBox or ComboBox or UpDownBase or ListView or ListBox && (Theme.Dark || control.BackColor.ToArgb() != SystemColors.Window.ToArgb()))
        {
            control.BackColor = Theme.Now.Field;
            control.ForeColor = Theme.Dark ? Theme.Ink : SystemColors.WindowText;
        }
        // The usual sunken edge is bright white on dark
        if (control is TextBox { BorderStyle: not BorderStyle.None } text)
            text.BorderStyle = Theme.Dark ? BorderStyle.FixedSingle : BorderStyle.Fixed3D;
        if (control is ListBox { BorderStyle: not BorderStyle.None } box)
            box.BorderStyle = Theme.Dark ? BorderStyle.FixedSingle : BorderStyle.Fixed3D;
        switch (control)
        {
            case ListView list:
                list.DrawColumnHeader -= DrawHeader;
                list.DrawItem -= DrawAsUsual;
                list.DrawSubItem -= DrawCell;
                list.DrawColumnHeader += DrawHeader;
                list.DrawItem += DrawAsUsual;
                list.DrawSubItem += DrawCell;
                list.OwnerDraw = Theme.Dark;
                break;
            case LinkLabel link:
                link.DisabledLinkColor = Theme.Now.TextOff;
                break;
            case CheckBox or RadioButton:
                control.Paint -= DrawTick;
                control.Paint += DrawTick;
                break;
            case UpDownBase { Controls.Count: > 0 } counter:
                counter.Controls[0].Paint -= DrawCounterButtons;
                counter.Controls[0].Paint += DrawCounterButtons;
                break;
        }
        if (control.IsHandleCreated)
            DressHandle(control);
        foreach (Control child in control.Controls)
            Dress(child);
    }

    private static void Added(object? sender, ControlEventArgs e)
    {
        if (e.Control != null)
            Dress(e.Control);
    }

    private static void HandleMade(object? sender, EventArgs e) => DressHandle((Control)sender!);

    // Only appearance: a Windows without these parts ignores the calls
    private static void DressHandle(Control control)
    {
        if (control is Form)
        {
            var dark = Theme.Dark ? 1 : 0;
            _ = DwmSetWindowAttribute(control.Handle, 20, ref dark, sizeof(int));
            return;
        }
        var part = control switch
        {
            TextBox or ComboBox or UpDownBase => "DarkMode_CFD",
            ListView or ListBox or RichTextBox or ScrollableControl { AutoScroll: true } => "DarkMode_Explorer",
            _ => null
        };
        if (part != null && (Theme.Dark || Dressed.TryGetValue(control, out _)))
        {
            _ = SetWindowTheme(control.Handle, Theme.Dark ? part : null, null);
            Dressed.AddOrUpdate(control, part);
            if (control is ListView) // the headings' bar beyond the last one
                _ = SetWindowTheme(SendMessage(control.Handle, 0x101F, IntPtr.Zero, IntPtr.Zero), Theme.Dark ? "DarkMode_ItemsView" : null, null);
        }
    }

    // The ones that were dark once, and need setting back
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Control, string> Dressed = new();

    private static void DrawAsUsual(object? sender, DrawListViewItemEventArgs e) => e.DrawDefault = false; // cell by cell

    // Windows draws the picked row's first cell in black
    private static void DrawCell(object? sender, DrawListViewSubItemEventArgs e)
    {
        if (e.Item == null || e.SubItem == null || sender is not ListView list)
            return;
        using (var back = new SolidBrush(e.Item.Selected ? (list.Focused ? Color.FromArgb(24, 92, 150) : Theme.Now.ButtonHover) : Theme.Now.Field))
            e.Graphics.FillRectangle(back, e.Bounds);
        var first = e.Item.SubItems[0].ForeColor;
        var colour = e.Item.UseItemStyleForSubItems || e.ColumnIndex == 0 ? first : e.SubItem.ForeColor;
        TextRenderer.DrawText(e.Graphics, e.SubItem.Text, list.Font, Rectangle.Inflate(e.Bounds, -4, 0),
            colour.IsSystemColor || e.Item.Selected && list.Focused ? Theme.Ink : colour,
            TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
    }

    private static void DrawHeader(object? sender, DrawListViewColumnHeaderEventArgs e)
    {
        using var back = new SolidBrush(Theme.Now.Button);
        using var line = new Pen(Theme.Now.ButtonEdge);
        e.Graphics.FillRectangle(back, e.Bounds);
        e.Graphics.DrawLine(line, e.Bounds.Right - 1, e.Bounds.Top + 3, e.Bounds.Right - 1, e.Bounds.Bottom - 4);
        var room = Rectangle.Inflate(e.Bounds, -6, 0);
        TextRenderer.DrawText(e.Graphics, e.Header?.Text, e.Font, room, Theme.Ink, TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
    }

    // Over the white box or circle that Windows drew
    private static void DrawTick(object? sender, PaintEventArgs e)
    {
        if (!Theme.Dark || sender is not ButtonBase box)
            return;
        var g = e.Graphics;
        var size = CheckBoxRenderer.GetGlyphSize(g, System.Windows.Forms.VisualStyles.CheckBoxState.UncheckedNormal);
        var side = size.Width;
        var at = new RectangleF(0, (box.Height - side) / 2f, side, side);
        using (var clear = new SolidBrush(Behind(box)))
            g.FillRectangle(clear, 0, at.Y - 2, side + 1, side + 4);
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        var on = box is CheckBox { Checked: true } or RadioButton { Checked: true };
        var ring = RectangleF.Inflate(at, -1f, -1f);
        using var fill = new SolidBrush(!box.Enabled ? Theme.Now.ButtonOff : on ? Theme.Accent : Theme.Now.Field);
        using var edge = new Pen(!box.Enabled ? Theme.Now.TextOff : on ? Theme.Accent : Theme.Muted);
        if (box is RadioButton)
        {
            g.FillEllipse(fill, ring);
            g.DrawEllipse(edge, ring);
            if (on)
                using (var dot = new SolidBrush(box.Enabled ? Theme.OnAccent : Theme.Now.TextOff))
                    g.FillEllipse(dot, RectangleF.Inflate(ring, -side / 4f, -side / 4f));
            return;
        }
        using (var path = Theme.Rounded(ring, side / 6f))
        {
            g.FillPath(fill, path);
            g.DrawPath(edge, path);
        }
        if (!on)
            return;
        using var tick = new Pen(box.Enabled ? Theme.OnAccent : Theme.Now.TextOff, side / 8f);
        g.DrawLines(tick, new[]
        {
            new PointF(at.X + side * 0.27f, at.Y + side * 0.52f), new PointF(at.X + side * 0.43f, at.Y + side * 0.68f), new PointF(at.X + side * 0.74f, at.Y + side * 0.34f)
        });
    }

    private static void DrawCounterButtons(object? sender, PaintEventArgs e)
    {
        if (!Theme.Dark || sender is not Control { Parent: { } counter } buttons)
            return;
        var g = e.Graphics;
        g.Clear(Theme.Now.Button);
        using var edge = new Pen(Theme.Now.ButtonEdge);
        g.DrawLine(edge, 0, 0, 0, buttons.Height);
        g.DrawLine(edge, 0, buttons.Height / 2, buttons.Width, buttons.Height / 2);
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        using var arrow = new SolidBrush(counter.Enabled ? Theme.Ink : Theme.Now.TextOff);
        float x = buttons.Width / 2f, s = buttons.Width / 5f, q = buttons.Height / 4f;
        g.FillPolygon(arrow, new[] { new PointF(x - s, q + s / 2), new PointF(x + s, q + s / 2), new PointF(x, q - s / 2) });
        g.FillPolygon(arrow, new[] { new PointF(x - s, 3 * q - s / 2), new PointF(x + s, 3 * q - s / 2), new PointF(x, 3 * q + s / 2) });
    }

    private static Color Behind(Control control)
    {
        for (var c = control; c != null; c = c.Parent)
            if (c.BackColor.A == 255)
                return c.BackColor;
        return Theme.Window;
    }

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr w, IntPtr l);

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr window, int attribute, ref int value, int size);

    [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)]
    private static extern int SetWindowTheme(IntPtr window, string? app, string? ids);

    private sealed class DarkMenus : ToolStripProfessionalRenderer
    {
        public DarkMenus() : base(new Colours()) => RoundedEdges = false;

        protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e)
        {
            e.TextColor = e.Item.Enabled ? Theme.Ink : Theme.Now.TextOff;
            base.OnRenderItemText(e);
        }

        private sealed class Colours : ProfessionalColorTable
        {
            public override Color ToolStripDropDownBackground => Theme.Card;
            public override Color ImageMarginGradientBegin => Theme.Card;
            public override Color ImageMarginGradientMiddle => Theme.Card;
            public override Color ImageMarginGradientEnd => Theme.Card;
            public override Color MenuBorder => Theme.Now.ButtonEdge;
            public override Color MenuItemBorder => Theme.Now.ButtonEdge;
            public override Color MenuItemSelected => Theme.Now.ButtonHover;
            public override Color MenuItemSelectedGradientBegin => Theme.Now.ButtonHover;
            public override Color MenuItemSelectedGradientEnd => Theme.Now.ButtonHover;
        }
    }
}

/// <summary>A window that opens in the look that is on, and follows it when it is switched.</summary>
public class ThemedForm : Form
{
    protected override void OnLoad(EventArgs e)
    {
        Looks.Dress(this);
        base.OnLoad(e);
    }
}

/// <summary>
/// Scrolls the form when the window is short. The room for the scroll bar is always kept, so
/// the boxes stay the same width when it comes and goes.
/// </summary>
internal sealed class ScrollArea : Panel
{
    private readonly Control _inside;

    public ScrollArea(Control inside)
    {
        LayoutOnce.HoldBack(this);
        _inside = inside;
        inside.Dock = DockStyle.None;
        inside.Location = Point.Empty;
        Dock = DockStyle.Fill;
        AutoScroll = true;
        BackColor = Theme.Window;
        Margin = Padding.Empty;
        Controls.Add(inside);
    }

    /// <summary>
    /// Scrolls to a control and shows what is around it. ScrollControlIntoView stops as soon as the
    /// control touches the bottom edge, where it is easily missed.
    /// </summary>
    public void BringToMiddle(Control control)
    {
        var top = RectangleToClient(control.RectangleToScreen(control.ClientRectangle)).Top - AutoScrollPosition.Y;
        AutoScrollPosition = new Point(0, Math.Max(0, top - (ClientSize.Height - control.Height) / 2));
    }

    protected override void OnLayout(LayoutEventArgs e)
    {
        var width = Math.Max(1, Width - SystemInformation.GetVerticalScrollBarWidthForDpi(DeviceDpi));
        if (_inside != null && _inside.MaximumSize.Width != width)
        {
            _inside.MinimumSize = Size.Empty;
            _inside.MaximumSize = new Size(width, 0);
            _inside.MinimumSize = new Size(width, 0);
        }
        base.OnLayout(e);
    }
}
