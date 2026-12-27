using System.Diagnostics;
using System.Runtime.InteropServices;

namespace RipDisc.WinForms;

/// <summary>
/// One RipDisc window: starting the app again (a second click on the shortcut) opens a new
/// tab in the window that is already open instead of another window, unless that window was
/// still appearing when it was clicked. Trigger: six clicks
/// while the first window was still appearing opened six windows (2026-12-22).
/// </summary>
internal static class SingleWindow
{
    private static readonly IntPtr Broadcast = 0xFFFF;
    private const string MutexName = @"Local\RipDiscGui-OneWindow";
    internal static readonly int NewTabMessage = RegisterWindowMessage("RipDiscGui.NewTab");

    /// <summary>
    /// True when this is the first copy (keep the returned mutex alive); false when another
    /// window was found and asked for a new tab, so this copy should just exit.
    /// </summary>
    public static bool TryBecomeTheWindow(out Mutex? mutex)
    {
        mutex = new Mutex(true, MutexName, out var first);
        if (first)
            return true;
        mutex.Dispose();
        mutex = null;

        // The first copy may still be opening: give its window a few seconds to appear
        for (var attempt = 0; attempt < 20; attempt++)
        {
            var handle = FindOtherWindow();
            if (handle != IntPtr.Zero)
            {
                // To all windows, as the one found may be a "Name the episodes?" window; only the main one listens
                PostMessage(Broadcast, NewTabMessage, (IntPtr)StartedAt(), IntPtr.Zero);
                AllowSetForegroundWindow(-1);
                return false;
            }
            Thread.Sleep(250);
        }
        // No window found (it is closing, or hung): exit anyway rather than pile up windows
        return false;
    }

    // When this copy was started, on the clock both copies share
    private static long StartedAt()
    {
        using var self = Process.GetCurrentProcess();
        return Environment.TickCount64 - (long)(DateTime.Now - self.StartTime).TotalMilliseconds;
    }

    private static IntPtr FindOtherWindow()
    {
        using var self = Process.GetCurrentProcess();
        foreach (var p in Process.GetProcessesByName(self.ProcessName))
        {
            using (p)
            {
                if (p.Id != self.Id && p.MainWindowHandle != IntPtr.Zero)
                    return p.MainWindowHandle;
            }
        }
        return IntPtr.Zero;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int RegisterWindowMessage(string message);

    [DllImport("user32.dll")]
    private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool AllowSetForegroundWindow(int processId);
}
