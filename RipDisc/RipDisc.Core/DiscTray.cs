using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace RipDisc.Core;

/// <summary>Opens a disc drive's tray, with or without a disc in it.</summary>
public static class DiscTray
{
    /// <summary>Null when it opened, else why not. Can take some seconds: not for the window's thread.</summary>
    public static string? Open(string drive)
    {
        using var handle = CreateFile($@"\\.\{drive.Trim().TrimEnd('\\', ':')}:", 0x80000000, 3, IntPtr.Zero, 3, 0, IntPtr.Zero);
        return !handle.IsInvalid && DeviceIoControl(handle, 0x2D4808, IntPtr.Zero, 0, IntPtr.Zero, 0, out _, IntPtr.Zero)
            ? null : Marshal.GetPInvokeErrorMessage(Marshal.GetLastWin32Error()).Trim();
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool DeviceIoControl(SafeFileHandle device, uint code, IntPtr input, int inputSize, IntPtr output, int outputSize, out int returned, IntPtr overlapped);
}
