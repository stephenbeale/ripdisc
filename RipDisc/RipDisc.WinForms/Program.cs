namespace RipDisc.WinForms;

static class Program
{
    [STAThread]
    static void Main()
    {
        // A second start opens a new tab in the window already open
        if (!SingleWindow.TryBecomeTheWindow(out var mutex))
            return;
        using (mutex)
        {
            ApplicationConfiguration.Initialize();
            Application.Run(new MainForm());
        }
    }
}
