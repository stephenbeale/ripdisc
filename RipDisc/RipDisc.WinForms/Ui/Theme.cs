using System.Drawing.Drawing2D;

namespace RipDisc.WinForms.Ui;

/// <summary>The app's colours and fonts: the logo's yellow and black on a warm light grey, or on dark grey.</summary>
internal static class Theme
{
    // The colours in use, light or dark; Looks.Set switches them
    public static Palette Now { get; set; } = Palette.Light;
    public static bool Dark => Now == Palette.Dark;

    public static Color Window => Now.Window;
    public static Color Card => Now.Card;
    public static Color Border => Now.Border;
    public static Color Ink => Now.Ink;
    public static Color Muted => Now.Muted;
    public static Color Link => Now.Link;
    public static Color Good => Now.Good;
    public static Color Bad => Now.Bad;
    public static Color Bar => Now.Bar;

    // The logo's yellow, with dark text on it, in both
    public static readonly Color Accent = Color.FromArgb(255, 210, 31);
    public static readonly Color AccentHover = Color.FromArgb(255, 221, 84);
    public static readonly Color AccentDown = Color.FromArgb(236, 190, 10);
    public static readonly Color OnAccent = Color.FromArgb(28, 28, 30);

    // The log: a soft near-black, not pure black, with quiet text and few bright colours
    public static readonly Color LogBack = Color.FromArgb(24, 26, 31);
    public static readonly Color LogText = Color.FromArgb(212, 215, 221);
    public static readonly Color LogDim = Color.FromArgb(128, 134, 146);
    public static readonly Color LogTime = Color.FromArgb(96, 102, 114);
    public static readonly Color LogHeading = Color.FromArgb(126, 184, 246);
    public static readonly Color LogGood = Color.FromArgb(118, 207, 146);
    public static readonly Color LogWarn = Color.FromArgb(240, 186, 88);
    public static readonly Color LogBad = Color.FromArgb(247, 126, 118);

    public static readonly Font Body = new("Segoe UI", 9.5f);
    public static readonly Font Small = new("Segoe UI", 8.75f);
    public static readonly Font Strong = new("Segoe UI Semibold", 9.5f);
    public static readonly Font Heading = new("Segoe UI Semibold", 11f);
    public static readonly Font Mono = MonoFont(9.5f, FontStyle.Regular);
    public static readonly Font MonoBold = MonoFont(9.5f, FontStyle.Bold);
    public static readonly Font MonoSmall = MonoFont(8.5f, FontStyle.Regular);

    // Cascadia Mono comes with Windows 11; GDI+ silently swaps a missing font, so look first
    private static Font MonoFont(float size, FontStyle style)
    {
        var font = new Font("Cascadia Mono", size, style);
        if (font.Name == "Cascadia Mono")
            return font;
        font.Dispose();
        return new Font("Consolas", size + 0.5f, style);
    }

    public static GraphicsPath Rounded(RectangleF r, float radius)
    {
        var d = Math.Max(1f, radius * 2);
        var path = new GraphicsPath();
        path.AddArc(r.X, r.Y, d, d, 180, 90);
        path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }
}
