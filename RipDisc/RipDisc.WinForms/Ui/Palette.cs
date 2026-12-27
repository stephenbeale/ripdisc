namespace RipDisc.WinForms.Ui;

/// <summary>The colours that differ between the light and the dark look.</summary>
internal sealed class Palette
{
    public required Color Window { get; init; }
    public required Color Card { get; init; }
    public required Color Border { get; init; }
    public required Color Ink { get; init; }
    public required Color Muted { get; init; }
    public required Color Link { get; init; }
    public required Color Good { get; init; }
    public required Color Bad { get; init; }
    public required Color Bar { get; init; }
    public required Color Field { get; init; }
    public required Color Button { get; init; }
    public required Color ButtonHover { get; init; }
    public required Color ButtonDown { get; init; }
    public required Color ButtonOff { get; init; }
    public required Color ButtonEdge { get; init; }
    public required Color TextOff { get; init; }
    public required Color Track { get; init; }
    public required Color CloseHover { get; init; }

    public static readonly Palette Light = new()
    {
        Window = Color.FromArgb(242, 242, 239), Card = Color.White, Border = Color.FromArgb(222, 221, 215),
        Ink = Color.FromArgb(28, 28, 30), Muted = Color.FromArgb(104, 103, 98), Link = Color.FromArgb(0, 92, 170),
        Good = Color.FromArgb(24, 128, 72), Bad = Color.FromArgb(188, 44, 38), Bar = Color.FromArgb(28, 28, 30),
        Field = SystemColors.Window, Button = Color.White, ButtonHover = Color.FromArgb(244, 243, 239), ButtonDown = Color.FromArgb(222, 221, 216),
        ButtonOff = Color.FromArgb(236, 236, 232), ButtonEdge = Color.FromArgb(196, 195, 188), TextOff = Color.FromArgb(150, 149, 144),
        Track = Color.FromArgb(230, 229, 223), CloseHover = Color.FromArgb(216, 215, 209)
    };

    public static readonly Palette Dark = new()
    {
        Window = Color.FromArgb(36, 36, 39), Card = Color.FromArgb(47, 47, 51), Border = Color.FromArgb(66, 66, 71),
        Ink = Color.FromArgb(232, 232, 229), Muted = Color.FromArgb(169, 168, 163), Link = Color.FromArgb(120, 182, 245),
        Good = Color.FromArgb(112, 201, 141), Bad = Color.FromArgb(244, 130, 122), Bar = Color.FromArgb(20, 20, 22),
        Field = Color.FromArgb(56, 56, 61), Button = Color.FromArgb(62, 62, 67), ButtonHover = Color.FromArgb(75, 75, 81), ButtonDown = Color.FromArgb(52, 52, 56),
        ButtonOff = Color.FromArgb(50, 50, 54), ButtonEdge = Color.FromArgb(98, 98, 105), TextOff = Color.FromArgb(126, 126, 124),
        Track = Color.FromArgb(68, 68, 73), CloseHover = Color.FromArgb(70, 70, 75)
    };

    /// <summary>The same colour in another palette; one that is not the palette's own stays.</summary>
    public Color Back(Color c, Palette to) => Swap(c, (Window, to.Window), (Card, to.Card), (Field, to.Field), (Bar, to.Bar));

    public Color Text(Color c, Palette to) => Swap(c, (Ink, to.Ink), (Muted, to.Muted), (Link, to.Link), (Good, to.Good), (Bad, to.Bad));

    private static Color Swap(Color c, params (Color From, Color To)[] pairs)
    {
        foreach (var (from, to) in pairs)
            if (c.ToArgb() == from.ToArgb())
                return to;
        return c;
    }
}
