using System.Runtime.InteropServices;

namespace RipDisc.WinForms.Ui;

/// <summary>
/// The mouse wheel scrolls the form and never changes a choice: a closed drop-down or a number
/// box under the mouse would otherwise change its value unnoticed. An open list still scrolls.
/// </summary>
internal sealed class WheelGuard : IMessageFilter
{
    private const int WM_MOUSEWHEEL = 0x020A;

    public bool PreFilterMessage(ref Message m)
    {
        if (m.Msg != WM_MOUSEWHEEL)
            return false;
        var under = Control.FromChildHandle(m.HWnd);
        while (under != null && under is not (ComboBox or UpDownBase))
            under = under.Parent;
        if (under is null or ComboBox { DroppedDown: true })
            return false;
        for (var c = under.Parent; c != null; c = c.Parent)
            if (c is ScrollableControl { AutoScroll: true, VerticalScroll.Visible: true })
            {
                _ = SendMessage(c.Handle, m.Msg, m.WParam, m.LParam);
                break;
            }
        return true;
    }

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr w, IntPtr l);
}
