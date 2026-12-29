using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>A window that names the files of one folder. Not modal: the tabs stay usable.</summary>
internal abstract class RenameWindow : ThemedForm
{
    protected static readonly List<RenameWindow> Open = new(); // also those still reading
    private bool _quiet;

    protected string Folder { get; }

    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    protected bool Renaming { get; set; }

    protected RenameWindow(string folder)
    {
        Folder = folder;
        Open.Add(this);
        // Half-way through a rename is no time to close; it takes a moment
        FormClosing += (_, e) => e.Cancel |= Renaming;
        Disposed += (_, _) => Open.Remove(this);
    }

    public static bool AnyRenaming => Open.Any(d => d.Renaming);

    public static bool AnyIn(string folder) => Open.Any(d => d.Folder.StartsWith(folder.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase));

    /// <summary>The window for this folder, when there is one already.</summary>
    public static RenameWindow? For(string folder) =>
        Open.FirstOrDefault(d => d.Folder.TrimEnd('\\').Equals(folder.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Shows the window over <paramref name="over"/> and returns when it is closed. Quiet: it
    /// does not take the keyboard from what the user is doing; its taskbar button flashes.
    /// </summary>
    public async Task ShowAsync(Form over, bool quiet)
    {
        _quiet = quiet;
        Icon = over.Icon;
        var area = Screen.FromControl(over).WorkingArea;
        var step = LogicalToDeviceUnits(28) * Open.Count(d => d != this && d.Visible);
        var at = over.WindowState == FormWindowState.Minimized ? area : over.Bounds;
        Location = new Point(
            Math.Clamp(at.X + (at.Width - Width) / 2 + step, area.X, Math.Max(area.X, area.Right - Width)),
            Math.Clamp(at.Y + (at.Height - Height) / 2 + step, area.Y, Math.Max(area.Y, area.Bottom - Height)));
        var closed = new TaskCompletionSource();
        Disposed += (_, _) => closed.TrySetResult();
        Show();
        if (quiet)
            FlashWindow(Handle, true);
        await closed.Task;
    }

    protected override bool ShowWithoutActivation => _quiet;

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool FlashWindow(IntPtr window, bool invert);
}
