using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace RipDisc.Core;

/// <summary>A music CD's list of tracks: where each starts, in sectors (150 included). It identifies the album.</summary>
public sealed record CdToc(int First, int LeadOut, IReadOnlyList<int> Starts)
{
    private const int SessionGap = 11400;
    public int Tracks => Starts.Count;
    public TimeSpan Length => TimeSpan.FromSeconds((LeadOut - Starts[0]) / 75.0);

    /// <summary>The disc ID MusicBrainz uses.</summary>
    public string DiscId
    {
        get
        {
            var text = new StringBuilder($"{First:X2}{First + Tracks - 1:X2}{LeadOut:X8}");
            for (var track = 1; track <= 99; track++)
                text.Append((track >= First && track < First + Tracks ? Starts[track - First] : 0).ToString("X8"));
            return Convert.ToBase64String(SHA1.HashData(Encoding.ASCII.GetBytes(text.ToString()))).Replace('+', '.').Replace('/', '_').Replace('=', '-');
        }
    }

    /// <summary>For MusicBrainz's search by track lengths: "1+3+45150+150+15150+30150".</summary>
    public string Query => string.Join('+', new[] { First, First + Tracks - 1, LeadOut }.Concat(Starts));

    /// <summary>Asks Windows for the disc's table of contents. Null without a music CD. Quick: no audio is read.</summary>
    public static CdToc? Read(string drive)
    {
        using var handle = CreateFile($@"\\.\{drive.Trim().TrimEnd('\\', ':')}:", 0x80000000, 3, IntPtr.Zero, 3, 0, IntPtr.Zero);
        if (handle.IsInvalid)
            return null;
        var toc = new byte[804];
        return DeviceIoControl(handle, 0x24000, IntPtr.Zero, 0, toc, toc.Length, out var got, IntPtr.Zero) ? Parse(toc.AsSpan(0, got)) : null;
    }

    // CDROM_TOC: two bytes of length, first and last track, then 8 bytes a track; the last is the lead-out
    internal static CdToc? Parse(ReadOnlySpan<byte> toc)
    {
        if (toc.Length < 12)
            return null;
        int first = toc[2], count = toc[3] - first + 1;
        if (first < 1 || count < 1 || count > 99 || toc.Length < 4 + 8 * (count + 1))
            return null;
        var starts = new List<int>();
        for (var i = 0; i <= count; i++)
        {
            var entry = toc.Slice(4 + 8 * i, 8);
            var at = (entry[5] * 60 + entry[6]) * 75 + entry[7];
            var data = i < count && (entry[1] & 4) != 0;
            if (i == count)
                return starts.Count > 0 ? new CdToc(first, at, starts) : null;
            if (!data)
                starts.Add(at);
            else if (starts.Count > 0)
                return new CdToc(first, at - SessionGap, starts); // an enhanced CD: the data comes last, in its own session
            else
                return null; // starts with data: not a music CD
        }
        return null;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool DeviceIoControl(SafeFileHandle device, uint code, IntPtr input, int inputSize, byte[] output, int outputSize, out int returned, IntPtr overlapped);
}
