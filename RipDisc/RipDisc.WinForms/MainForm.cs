using RipDisc.Core;

namespace RipDisc.WinForms;

/// <summary>
/// The RipDisc window: any number of rips side by side, one per tab (<see cref="RipSessionControl"/>).
/// New tab: the "+" tab or Ctrl+T. Close a tab: its X, a middle click, or Ctrl+W.
/// Tabs never share a disc drive, a title or the encode queue (<see cref="RunClaims"/>).
/// </summary>
public class MainForm : Form
{
    private readonly RunClaims _claims = new();
    private readonly TabControl _tabs = new()
    {
        Dock = DockStyle.Fill, DrawMode = TabDrawMode.OwnerDrawFixed, Padding = new Point(22, 5),
        SizeMode = TabSizeMode.Normal
    };
    private readonly TabPage _plusPage = new() { Text = "+", ToolTipText = "New tab (Ctrl+T)" };
    private readonly ContextMenuStrip _tabMenu = new();
    private int _nextTabNumber = 1;
    private bool _closeWhenFinished;
    private TabPage? _menuPage;

    private const int WM_DEVICECHANGE = 0x0219;
    private const int DBT_DEVICEARRIVAL = 0x8000;
    private const int DBT_DEVICEREMOVECOMPLETE = 0x8004;
    private const int CloseBoxSize = 14;

    public MainForm()
    {
        Text = "RipDisc";
        Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        ClientSize = new Size(900, 680);
        MinimumSize = new Size(700, 500);
        StartPosition = FormStartPosition.CenterScreen;
        KeyPreview = true;

        _tabs.ShowToolTips = true;
        _tabs.TabPages.Add(_plusPage);
        _tabs.Selecting += OnSelectingTab;
        _tabs.SelectedIndexChanged += (_, _) => UpdateWindow();
        _tabs.DrawItem += DrawTab;
        _tabs.MouseUp += OnTabMouseUp;
        Controls.Add(_tabs);

        _tabMenu.Items.Add("New tab", null, (_, _) => AddTab());
        _tabMenu.Items.Add("Close tab", null, (_, _) => { if (_menuPage != null) CloseTab(_menuPage); });
        _tabMenu.Items.Add("New Music tab (audio CD)", null, (_, _) => AddMusicTab(new MusicTabRequest("", Array.Empty<string>(), null, false), null));

        AddTab();
    }

    private IEnumerable<ITabSession> Sessions =>
        _tabs.TabPages.Cast<TabPage>().Select(p => p.Tag).OfType<ITabSession>();

    private ITabSession? Current => _tabs.SelectedTab?.Tag as ITabSession;

    /// <summary>Adds a tab with a fresh rip form and shows it. There is no limit on the number of tabs.</summary>
    private void AddTab()
    {
        var number = _nextTabNumber++;
        var session = new RipSessionControl(_claims) { TabName = $"tab {number}" };
        var page = AddPage(session, session);
        session.MusicTabRequested += (_, request) => BeginInvoke(() => AddMusicTab(request, page));
    }

    /// <summary>
    /// A Music tab for a music CD, next to the tab that found it. When asked, the tab that found
    /// it closes (it was only the starting point and has nothing running).
    /// </summary>
    private void AddMusicTab(MusicTabRequest request, TabPage? from)
    {
        var number = _nextTabNumber++;
        var drive = request.Drive.Length > 0 ? request.Drive : null;
        var session = new AudioSessionControl(_claims, request.MusicDrives, drive, request.OutputDrive) { TabName = $"Music tab {number}" };
        AddPage(session, session);
        if (request.CloseRequestingTab && from?.Tag is ITabSession { IsRunning: false })
            RemoveTab(from);
    }

    private TabPage AddPage(ITabSession session, Control control)
    {
        var page = new TabPage { Tag = session, UseVisualStyleBackColor = true };
        page.Controls.Add(control);

        session.CaptionChanged += (_, _) => { page.Text = PaddedCaption(session.Caption); page.ToolTipText = session.Status; UpdateWindow(); };
        session.RunningChanged += (_, _) => { OtherTabsRefreshDrives(session); UpdateWindow(); CloseIfFinished(); };
        session.DriveFreed += (_, _) => OtherTabsRefreshDrives(session);
        session.AttentionNeeded += (_, _) => { if (_tabs.SelectedTab != page) _tabs.SelectedTab = page; Activate(); };

        page.Text = PaddedCaption(session.Caption);
        _tabs.TabPages.Insert(_tabs.TabPages.IndexOf(_plusPage), page);
        _tabs.SelectedTab = page;
        UpdateWindow();
        return page;
    }

    // Room for the close box drawn at the right of every tab
    private static string PaddedCaption(string caption) => caption + "       ";

    private void OnSelectingTab(object? sender, TabControlCancelEventArgs e)
    {
        if (e.TabPage == _plusPage)
        {
            e.Cancel = true;
            BeginInvoke(AddTab);
        }
    }

    /// <summary>Closes a tab; a tab with a rip running asks first, then stops the rip and closes when it has.</summary>
    private void CloseTab(TabPage page)
    {
        if (page.Tag is not ITabSession session)
            return;
        // The only tab cannot be closed (it has no cross); closing the window is how to leave
        if (!CanCloseTabs)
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
        if (MessageBox.Show(this, $"Close the tab \"{session.Caption}\"? Its log goes from the window; finished files are not touched.",
                "RipDisc", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes)
            RemoveTab(page);
    }

    private void RemoveTab(TabPage page)
    {
        if (!_tabs.TabPages.Contains(page))
            return;
        var index = _tabs.TabPages.IndexOf(page);
        // Pick the neighbour first, so removing the page never lands on the "+" tab
        if (_tabs.SelectedTab == page)
        {
            var realTabs = _tabs.TabPages.Count - 1;
            if (realTabs > 1)
                _tabs.SelectedIndex = index > 0 ? index - 1 : index + 1;
        }
        _tabs.TabPages.Remove(page);
        page.Dispose();
        if (!Sessions.Any())
            AddTab();
        UpdateWindow();
    }

    private void OnTabMouseUp(object? sender, MouseEventArgs e)
    {
        for (var i = 0; i < _tabs.TabPages.Count; i++)
        {
            var page = _tabs.TabPages[i];
            if (page == _plusPage || !_tabs.GetTabRect(i).Contains(e.Location))
                continue;
            if (e.Button == MouseButtons.Middle || (e.Button == MouseButtons.Left && CloseBox(_tabs.GetTabRect(i)).Contains(e.Location)))
                CloseTab(page);
            else if (e.Button == MouseButtons.Right)
            {
                _menuPage = page;
                _tabMenu.Items[1].Enabled = CanCloseTabs;
                _tabMenu.Show(_tabs, e.Location);
            }
            return;
        }
    }

    private bool CanCloseTabs => Sessions.Count() > 1;

    private static Rectangle CloseBox(Rectangle tab) =>
        new(tab.Right - CloseBoxSize - 6, tab.Top + (tab.Height - CloseBoxSize) / 2, CloseBoxSize, CloseBoxSize);

    private void DrawTab(object? sender, DrawItemEventArgs e)
    {
        var page = _tabs.TabPages[e.Index];
        var rect = _tabs.GetTabRect(e.Index);
        var selected = e.Index == _tabs.SelectedIndex;
        using (var back = new SolidBrush(selected ? SystemColors.Window : SystemColors.Control))
            e.Graphics.FillRectangle(back, rect);

        var font = _tabs.Font;
        if (page == _plusPage)
        {
            TextRenderer.DrawText(e.Graphics, "+", new Font(font.FontFamily, font.Size + 3, FontStyle.Bold), rect, SystemColors.ControlText,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            return;
        }

        var session = page.Tag as ITabSession;
        var colour = session?.Caption[0] switch
        {
            '\u2713' => Color.ForestGreen,
            '\u2717' => Color.Firebrick,
            _ => SystemColors.ControlText
        };
        var textRect = new Rectangle(rect.X + 6, rect.Y, rect.Width - CloseBoxSize - 14, rect.Height);
        TextRenderer.DrawText(e.Graphics, session?.Caption ?? page.Text.Trim(), font, textRect, colour,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        // The close box: a small cross drawn with lines (a "x" character clips at some sizes).
        // None on the only tab: it cannot be closed.
        if (!CanCloseTabs)
            return;
        var box = CloseBox(rect);
        box.Inflate(-3, -3);
        using var pen = new Pen(SystemColors.GrayText, 1.6f);
        e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        e.Graphics.DrawLine(pen, box.Left, box.Top, box.Right, box.Bottom);
        e.Graphics.DrawLine(pen, box.Left, box.Bottom, box.Right, box.Top);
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
        _tabs.Invalidate();
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        switch (keyData)
        {
            case Keys.Control | Keys.T:
                AddTab();
                return true;
            case Keys.Control | Keys.W:
                if (_tabs.SelectedTab is { } page && page != _plusPage)
                    CloseTab(page);
                return true;
            case Keys.Control | Keys.Tab:
            case Keys.Control | Keys.Shift | Keys.Tab:
                var count = _tabs.TabPages.Count - 1; // not the "+" tab
                if (count > 1)
                {
                    var step = keyData.HasFlag(Keys.Shift) ? count - 1 : 1;
                    _tabs.SelectedIndex = (_tabs.SelectedIndex + step) % count;
                }
                return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        // The app was started again: open a new tab here and come to the front
        if (m.Msg == SingleWindow.NewTabMessage)
        {
            BeginInvoke(() =>
            {
                if (WindowState == FormWindowState.Minimized)
                    WindowState = FormWindowState.Normal;
                AddTab();
                Activate();
            });
            return;
        }
        // A disc inserted or ejected: every tab re-reads the labels
        if (m.Msg == WM_DEVICECHANGE && (m.WParam == DBT_DEVICEARRIVAL || m.WParam == DBT_DEVICEREMOVECOMPLETE))
            BeginInvoke(() => { foreach (var s in Sessions) _ = s.RefreshOpticalDrivesAsync(); });
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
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
