using System.Runtime.InteropServices;
using RipDisc.Core;

namespace RipDisc.WinForms.Ui;

/// <summary>Progress on the window's taskbar button: green as the rips get on, red after a failure.</summary>
internal sealed class TaskbarProgress
{
    /// <summary>Sent by Windows when the button exists; before that nothing can be shown on it.</summary>
    public static readonly int ButtonCreated = (int)RegisterWindowMessage("TaskbarButtonCreated");

    private const int None = 0, Unknown = 1, Normal = 2, Error = 4;
    private ITaskbarList3? _list;
    private bool _broken;
    private TaskbarState? _shown;

    public void Forget() => _shown = null;

    public void Show(IntPtr window, TaskbarState state)
    {
        if (_broken || _shown == state)
            return;
        try
        {
            if (_list == null)
            {
                _list = (ITaskbarList3)new TaskbarList();
                _list.HrInit();
            }
            // A full bar when nothing runs any more; a red sliver would be missed
            var percent = state.Percent ?? (state.Failed ? 100 : 0);
            _list.SetProgressState(window, state.Failed ? Error : !state.Running ? None : state.Percent == null ? Unknown : Normal);
            if (state.Failed || state is { Running: true, Percent: not null })
                _list.SetProgressValue(window, (ulong)Math.Max(1, percent), 100);
            _shown = state;
        }
        catch (Exception ex) when (ex is COMException or InvalidCastException)
        {
            _broken = true; // no taskbar (another shell): the rips go on without it
        }
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern uint RegisterWindowMessage(string name);

    [ComImport, Guid("56FDF344-FD6D-11d0-958A-006097C9A090"), ClassInterface(ClassInterfaceType.None)]
    private class TaskbarList { }

    // The methods up to SetProgressState, in the order Windows has them
    [ComImport, Guid("ea1afb91-9e28-4b86-90e9-9e9f8a5eefaf"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ITaskbarList3
    {
        void HrInit();
        void AddTab(IntPtr window);
        void DeleteTab(IntPtr window);
        void ActivateTab(IntPtr window);
        void SetActiveAlt(IntPtr window);
        void MarkFullscreenWindow(IntPtr window, [MarshalAs(UnmanagedType.Bool)] bool fullscreen);
        void SetProgressValue(IntPtr window, ulong completed, ulong total);
        void SetProgressState(IntPtr window, int state);
    }
}
