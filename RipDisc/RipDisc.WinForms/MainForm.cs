using RipDisc.Core;
using RipDisc.WinForms.Ui;

namespace RipDisc.WinForms;

/// <summary>
/// The RipDisc window: any number of rips side by side, one per tab (<see cref="RipSessionControl"/>).
/// New tab: the "+" tab or Ctrl+T. Close a tab: its X, a middle click, or Ctrl+W.
/// Tabs never share a disc drive, a title or the encode queue (<see cref="RunClaims"/>).
/// </summary>
public class MainForm : ThemedForm
{
    private readonly RunClaims _claims = new();
    private readonly TabStrip _tabs = new();
    private readonly Panel _content = new() { Dock = DockStyle.Fill, BackColor = Theme.Window };
    private readonly ContextMenuStrip _tabMenu = new();
    private int _nextTabNumber = 1;
    private bool _closeWhenFinished;
    private SessionTab? _menuTab;

    private const int WM_DEVICECHANGE = 0x0219;
    private const int DBT_DEVICEARRIVAL = 0x8000;
    private const int DBT_DEVICEREMOVECOMPLETE = 0x8004;

    public MainForm()
    {
        Text = "RipDisc";
        Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        SuspendLayout(); // scaled once, when everything below is in place
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = Theme.Body;
        BackColor = Theme.Window;
        ClientSize = new Size(1180, 780);
        MinimumSize = new Size(860, 560);
        StartPosition = FormStartPosition.CenterScreen;
        KeyPreview = true;

        _tabs.SelectedChanged += ShowTab;
        _tabs.CloseRequested += CloseTab;
        _tabs.NewTabRequested += AddTab;
        _tabs.SettingsRequested += OpenSettings;
        _tabs.LogsRequested += () => OpenLogs();
        _tabs.LookRequested += Looks.Toggle;
        _tabs.HelpWanted += OpenHelp;
        _tabs.AboutRequested += OpenAbout;
        _tabs.MenuRequested += (tab, at) =>
        {
            _menuTab = tab;
            _tabMenu.Items[1].Enabled = _tabs.CanClose;
            _tabMenu.Show(_tabs, at);
        };
        Controls.Add(_content);
        Controls.Add(_tabs);

        _tabMenu.Items.Add("New tab", null, (_, _) => AddTab());
        _tabMenu.Items.Add("Close tab", null, (_, _) => { if (_menuTab != null) CloseTab(_menuTab); });
        _tabMenu.Items.Add("New Music tab (music CD, audiobook, course)", null, (_, _) => AddMusicTab(new MusicTabRequest("", Array.Empty<string>(), null, false), null));

        ResumeLayout(false);
        PerformLayout();
        AddTab();
    }

    private long _shownAt;

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        _shownAt = Environment.TickCount64;
    }

    // On a small or scaled-up screen the usual size does not fit
    protected override void OnLoad(EventArgs e)
    {
        var screen = Screen.FromControl(this).WorkingArea;
        if (Width > screen.Width || Height > screen.Height)
        {
            MinimumSize = new Size(Math.Min(MinimumSize.Width, screen.Width), Math.Min(MinimumSize.Height, screen.Height));
            Size = new Size(Math.Min(Width, screen.Width), Math.Min(Height, screen.Height));
            Location = new Point(screen.X + (screen.Width - Width) / 2, screen.Y + (screen.Height - Height) / 2);
        }
        base.OnLoad(e);
    }

    private IEnumerable<ITabSession> Sessions => _tabs.Tabs.Select(t => t.Session);

    private ITabSession? Current => _tabs.Selected?.Session;

    // The new tab is shown before the old one is hidden, so the window never flashes empty
    private void ShowTab(SessionTab? tab)
    {
        if (tab != null)
        {
            LayoutOnce.Show(tab.Content);
            tab.Content.BringToFront();
        }
        foreach (var other in _tabs.Tabs.Where(t => t != tab))
            other.Content.Visible = false;
        UpdateWindow();
    }

    private LogsWindow? _logs;

    /// <summary>One window for the logs; asked for again, it comes to the front with the newest.</summary>
    private void OpenLogs(string? pick = null)
    {
        if (_logs is { IsDisposed: false })
        {
            if (_logs.WindowState == FormWindowState.Minimized)
                _logs.WindowState = FormWindowState.Normal;
            _logs.Activate();
            _ = _logs.LoadAsync(pick);
            return;
        }
        _logs = new LogsWindow(() => new[] { RipConfig.Load().LogDirectory, RipLogs.MusicFolder },
            () => Sessions.Where(s => s.IsRunning).Select(s => s.LogLocation).OfType<string>().ToList(), pick) { Icon = Icon, StartPosition = FormStartPosition.CenterScreen };
        _logs.Show();
    }

    private void OpenAbout()
    {
        using var about = new AboutDialog();
        about.ShowDialog(this);
    }

    private void OpenHelp()
    {
        using var help = new HelpWindow { Icon = Icon };
        if (help.ShowDialog(this) == DialogResult.OK && help.Picked is { } action)
            GoTo(action);
    }

    /// <summary>Opens the function picked in Help, or shows where it is.</summary>
    internal void GoTo(HelpAction action)
    {
        switch (action)
        {
            case HelpAction.NewTab: AddTab(); break;
            case HelpAction.CloseTab when _tabs.CanClose: CloseTab(_tabs.Selected!); break;
            case HelpAction.CloseTab:
                MessageBox.Show(this, "This is the only tab. To leave, close the window.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
                break;
            case HelpAction.MusicCd: AddMusicTab(new MusicTabRequest("", Array.Empty<string>(), null, false), null); break;
            case HelpAction.Logs: OpenLogs(); break;
            case HelpAction.Settings: OpenSettings(); break;
            case HelpAction.Look: Looks.Toggle(); break;
            case HelpAction.About: OpenAbout(); break;
            // A Music tab has its own Cancel
            case HelpAction.CancelRip when Current is AudioSessionControl music: music.ShowCancel(); break;
            default: RipTabFor(action).GoTo(action); break;
        }
    }

    // This tab when it can do it now; otherwise another, or a new one: a running rip locks its form
    private RipSessionControl RipTabFor(HelpAction action)
    {
        var tab = new[] { _tabs.Selected }.Concat(_tabs.Tabs).FirstOrDefault(t => t?.Session is RipSessionControl rip && rip.CanGoTo(action));
        if (tab == null)
            AddTab();
        else
            _tabs.Selected = tab;
        return (RipSessionControl)Current!;
    }

    private void OpenSettings()
    {
        using var settings = new SettingsDialog();
        if (settings.ShowDialog(this) != DialogResult.OK)
            return;
        foreach (var session in Sessions)
            session.ReloadConfig();
    }

    /// <summary>Adds a tab with a fresh rip form and shows it. There is no limit on the number of tabs.</summary>
    private void AddTab() => AddPage(number => NewRipForm(number));

    /// <summary>
    /// A Music tab for a music CD, next to the tab that found it. When asked, the tab that found
    /// it closes (it was only the starting point and has nothing running).
    /// </summary>
    private void AddMusicTab(MusicTabRequest request, SessionTab? from)
    {
        AddPage(number => NewMusicForm(number, request));
        if (request.CloseRequestingTab && from is { Session.IsRunning: false })
            RemoveTab(from);
    }

    private RipSessionControl NewRipForm(int number) => new(_claims) { TabName = $"tab {number}" };

    private AudioSessionControl NewMusicForm(int number, MusicTabRequest request) =>
        new(_claims, request.MusicDrives, request.Drive.Length > 0 ? request.Drive : null, request.OutputDrive) { TabName = $"Music tab {number}" };

    private void AddPage(Func<int, ITabSession> make)
    {
        var number = _nextTabNumber++;
        var page = new SessionTab { Number = number, Session = make(number) };
        Connect(page);
        _tabs.Add(page);
        UpdateWindow();
    }

    // A form just made for a tab
    private void Connect(SessionTab page)
    {
        var session = page.Session;
        page.Content.Visible = false;
        _content.Controls.Add(page.Content);

        session.CaptionChanged += (_, _) => UpdateWindow();
        session.LogRequested += (_, log) => OpenLogs(log);
        session.RunningChanged += (_, _) => { NoteFailure(session); OtherTabsRefreshDrives(session); UpdateWindow(); CloseIfFinished(); };
        session.DriveFreed += (_, _) => OtherTabsRefreshDrives(session);
        session.AttentionNeeded += (_, _) => { _tabs.Selected = page; Activate(); };
        session.OtherKindWanted += (_, _) => BeginInvoke(() => SwitchKind(page));
        if (session is RipSessionControl rip)
        {
            rip.SettingsRequested += (_, _) => BeginInvoke(OpenSettings);
            rip.MusicTabRequested += (_, request) => BeginInvoke(() => AddMusicTab(request, page));
        }
    }

    /// <summary>
    /// DVD / Blu-ray or Music CD, in the same tab. What was typed is kept for switching back.
    /// A tab with a rip running stays as it is: the other kind gets a new tab.
    /// </summary>
    private void SwitchKind(SessionTab page)
    {
        if (!_tabs.Tabs.Contains(page))
            return;
        var old = page.Session;
        if (old.IsRunning)
        {
            if (old is RipSessionControl busy)
                AddMusicTab(busy.MusicRequest(), null);
            else
                AddTab();
            return;
        }
        if (page.Spare is { } spare)
        {
            page.Session = spare;
            // It heard nothing while it was away
            spare.ReloadConfig();
            _ = spare.RefreshOpticalDrivesAsync();
        }
        else
        {
            page.Session = old is RipSessionControl rip ? NewMusicForm(page.Number, rip.MusicRequest()) : NewRipForm(page.Number);
            Connect(page);
        }
        page.Spare = old;
        ShowTab(_tabs.Selected);
        ((Control)old).Visible = false;
        page.Session.StartButton.Focus();
    }

    /// <summary>Closes a tab; a tab with a rip running asks first, then stops the rip and closes when it has.</summary>
    private void CloseTab(SessionTab page)
    {
        var session = page.Session;
        // The only tab cannot be closed (it has no cross); closing the window is how to leave
        if (!_tabs.CanClose)
            return;
        if (session.IsRunning)
        {
            var answer = MessageBox.Show(this, $"\"{session.Caption}\" is still running. Stop it and close the tab?",
                "RipDisc", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes)
                return;
            // Let the pipeline stop MakeMKV/HandBrake and write its log, then close the tab
            void CloseWhenStopped(object? s, EventArgs a)
            {
                if (session.IsRunning)
                    return;
                session.RunningChanged -= CloseWhenStopped;
                BeginInvoke(() => RemoveTab(page));
            }
            session.RunningChanged += CloseWhenStopped;
            session.StopRun();
            return;
        }
        // Every close asks: the X sits next to the title and is easy to hit by mistake
        if (TaskDialog.ShowDialog(this, CloseTabQuestion(session.Caption, session.LogLocation)).Tag is true)
            RemoveTab(page);
    }

    internal static TaskDialogPage CloseTabQuestion(string caption, string? log)
    {
        // Only asked when nothing runs in the tab, so it is just a guard against a slip of the mouse
        var close = new TaskDialogButton("Yes") { Tag = true };
        var keep = new TaskDialogButton("No");
        var page = new TaskDialogPage
        {
            Caption = "RipDisc",
            Heading = "Safe to close",
            Text = $"Nothing is running in \"{caption}\". Close the tab?",
            AllowCancel = true,
            Buttons = { close, keep },
            DefaultButton = keep
        };
        if (log == null)
            return page;
        var folder = log.EndsWith(".log", StringComparison.OrdinalIgnoreCase) ? "log" : "logs";
        page.Footnote = new TaskDialogFootnote($"The {folder} stay{(folder == "log" ? "s" : "")} here: {log}");
        var show = new TaskDialogButton($"Show {folder}") { AllowCloseDialog = false };
        show.Click += (_, _) =>
        {
            var target = folder == "log" && File.Exists(log) ? $"/select,\"{log}\"" : $"\"{(folder == "log" ? Path.GetDirectoryName(log) : log)}\"";
            try { using var _ = System.Diagnostics.Process.Start("explorer.exe", target); }
            catch (System.ComponentModel.Win32Exception) { }
        };
        page.Buttons.Add(show); // after Yes and No
        return page;
    }

    private void RemoveTab(SessionTab page)
    {
        if (!_tabs.Tabs.Contains(page))
            return;
        _tabs.Remove(page);
        foreach (var form in new[] { page.Content, page.Spare as Control }.OfType<Control>())
        {
            _content.Controls.Remove(form);
            form.Dispose();
        }
        if (!Sessions.Any())
            AddTab();
        UpdateWindow();
    }

    // A rip starting or ending in one tab changes which drives the other tabs may read
    private void OtherTabsRefreshDrives(ITabSession changed)
    {
        foreach (var session in Sessions.Where(s => s != changed && !s.IsRunning))
            _ = session.RefreshOpticalDrivesAsync();
    }

    private void UpdateWindow()
    {
        _tabs.Invalidate();
        var running = Sessions.Count(s => s.IsRunning);
        var current = Current;
        Text = running switch
        {
            0 => "RipDisc",
            1 => "RipDisc - 1 rip running",
            _ => $"RipDisc - {running} rips running"
        };
        if (current?.IsRunning == true)
            Text += $" - {current.Status}";
        AcceptButton = current?.StartButton;
        ShowTaskbar();
        _tabs.Invalidate();
    }

    private readonly TaskbarProgress _taskbar = new();
    private bool _unseenFailure;

    // Red until somebody comes to look; not at all when they are looking already
    private void NoteFailure(ITabSession session)
    {
        if (!session.IsRunning && session.Failed && ActiveForm == null)
            _unseenFailure = true;
    }

    protected override void OnActivated(EventArgs e)
    {
        base.OnActivated(e);
        _unseenFailure = false;
        ShowTaskbar();
    }

    private void ShowTaskbar()
    {
        if (IsHandleCreated)
            _taskbar.Show(Handle, TaskbarState.Of(Sessions.Where(s => s.IsRunning).Select(s => s.Progress).ToList(), _unseenFailure));
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        switch (keyData)
        {
            case Keys.F1:
                OpenHelp();
                return true;
            case Keys.Control | Keys.T:
                AddTab();
                return true;
            case Keys.Control | Keys.W:
                if (_tabs.Selected is { } page)
                    CloseTab(page);
                return true;
            case Keys.Control | Keys.Tab:
            case Keys.Control | Keys.Shift | Keys.Tab:
                _tabs.SelectNext(keyData.HasFlag(Keys.Shift) ? -1 : 1);
                return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        // Windows has made (or remade) the taskbar button: what it showed is gone
        if (m.Msg == TaskbarProgress.ButtonCreated)
        {
            _taskbar.Forget();
            ShowTaskbar();
            return;
        }
        // The app was started again: open a new tab here and come to the front
        if (m.Msg == SingleWindow.NewTabMessage)
        {
            var newTab = ShortcutClick.WantsNewTab(m.WParam.ToInt64(), _shownAt);
            BeginInvoke(() =>
            {
                if (WindowState == FormWindowState.Minimized)
                    WindowState = FormWindowState.Normal;
                if (newTab)
                    AddTab();
                Activate();
            });
            return;
        }
        // A disc inserted or ejected: every tab re-reads the labels
        if (m.Msg == WM_DEVICECHANGE && (m.WParam == DBT_DEVICEARRIVAL || m.WParam == DBT_DEVICEREMOVECOMPLETE))
        {
            var inserted = m.WParam == DBT_DEVICEARRIVAL ? OpticalDrives(m.LParam) : Array.Empty<string>();
            BeginInvoke(() =>
            {
                foreach (var s in Sessions)
                {
                    s.DiscInserted(inserted, inFront: s == Current);
                    _ = s.RefreshOpticalDrivesAsync();
                }
            });
        }
    }

    // The optical drives a DEV_BROADCAST_VOLUME message is about, "D:". Drive types only: no disc is read
    private static string[] OpticalDrives(IntPtr message)
    {
        const int volume = 2;
        if (message == IntPtr.Zero || System.Runtime.InteropServices.Marshal.ReadInt32(message, 4) != volume)
            return Array.Empty<string>();
        return DriveLetters.FromMask(System.Runtime.InteropServices.Marshal.ReadInt32(message, 12))
            .Where(d => new DriveInfo(d).DriveType == DriveType.CDRom).ToArray();
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (RenameWindow.AnyRenaming)
        {
            e.Cancel = true;
            _closeWhenFinished = false;
            MessageBox.Show(this, "Episodes are being renamed. That takes a moment; close RipDisc when it is done.", "RipDisc", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var running = Sessions.Where(s => s.IsRunning).ToList();
        if (running.Count > 0)
        {
            e.Cancel = true;
            if (_closeWhenFinished)
                return;
            var what = running.Count == 1 ? "A rip is still running" : $"{running.Count} rips are still running";
            var answer = MessageBox.Show(this, $"{what}. Stop {(running.Count == 1 ? "it" : "them all")} and close RipDisc?",
                "RipDisc", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (answer == DialogResult.Yes)
            {
                // Let each pipeline stop its processes and write its log, then close
                _closeWhenFinished = true;
                foreach (var s in running)
                    s.StopRun();
            }
            return;
        }
        var open = Sessions.Count();
        if (open > 1 && !_closeWhenFinished && e.CloseReason == CloseReason.UserClosing &&
            MessageBox.Show(this, $"Close RipDisc and its {open} tabs? No rip is running.", "RipDisc",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
        {
            e.Cancel = true;
            return;
        }
        base.OnFormClosing(e);
    }

    private void CloseIfFinished()
    {
        if (_closeWhenFinished && !Sessions.Any(s => s.IsRunning))
            BeginInvoke(Close);
    }
}
