namespace RipDisc.WinForms;

static class Program
{
    [STAThread]
    static void Main()
    {
        // Windows PowerShell writes in the console code page (850 etc.), read by Music tabs
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
        // A second start opens a new tab in the window already open
        if (!SingleWindow.TryBecomeTheWindow(out var mutex))
            return;
        using (mutex)
        {
            ApplicationConfiguration.Initialize();
            Ui.Looks.Set(Core.AppSettings.Load(Core.AppSettings.DefaultPath).DarkMode);
            Application.AddMessageFilter(new Ui.WheelGuard());
            Application.Run(new MainForm());
        }
    }
}
