using System.Runtime.InteropServices;

namespace RipDisc.Core;

/// <summary>Whether another program has a file open, and which one (Windows' Restart Manager, as Explorer asks it).</summary>
public static class FileUse
{
    public static bool InUse(string path)
    {
        try
        {
            using var _ = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None);
            return false;
        }
        catch (Exception ex) when (ex is FileNotFoundException or DirectoryNotFoundException or UnauthorizedAccessException) { return false; }
        catch (IOException) { return true; }
    }

    /// <summary>The names of the programs that have any of these files open; empty when Windows cannot tell.</summary>
    public static IReadOnlyList<string> Programs(IEnumerable<string> paths)
    {
        var files = paths.ToArray();
        if (files.Length == 0 || RmStartSession(out var session, 0, new char[33]) != 0)
            return Array.Empty<string>();
        try
        {
            if (RmRegisterResources(session, (uint)files.Length, files, 0, IntPtr.Zero, 0, null) != 0)
                return Array.Empty<string>();
            uint count = 32, reasons = 0;
            var found = new ProcessInfo[count];
            if (RmGetList(session, out _, ref count, found, ref reasons) != 0)
                return Array.Empty<string>();
            return found.Take((int)count).Select(p => p.Name).Where(n => n.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }
        finally { _ = RmEndSession(session); }
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ProcessInfo
    {
        public int Id;
        public System.Runtime.InteropServices.ComTypes.FILETIME Started;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)] public string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)] public string Service;
        public int Kind;
        public uint Status;
        public uint Session;
        [MarshalAs(UnmanagedType.Bool)] public bool CanRestart;
    }

    [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
    private static extern int RmStartSession(out uint session, int flags, [Out] char[] key);
    [DllImport("rstrtmgr.dll")]
    private static extern int RmEndSession(uint session);
    [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
    private static extern int RmRegisterResources(uint session, uint files, string[] names, uint programs, IntPtr ids, uint services, string[]? serviceNames);
    [DllImport("rstrtmgr.dll")]
    private static extern int RmGetList(uint session, out uint needed, ref uint count, [In, Out] ProcessInfo[] found, ref uint reasons);
}
