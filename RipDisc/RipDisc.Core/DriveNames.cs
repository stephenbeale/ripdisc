using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace RipDisc.Core;

/// <summary>
/// What drives are called in the app: "Elements (F:)" or "Blu-ray drive (G:)". The user's own
/// names belong to the drive itself, so they stay with it when Windows gives it another letter.
/// </summary>
public sealed class DriveNames
{
    private readonly string _settingsPath;
    private readonly Func<string, string?> _idOf;
    private Dictionary<string, string>? _names;

    /// <summary>A name was given, changed or taken away.</summary>
    public event EventHandler? Changed;

    public DriveNames(string settingsPath, Func<string, string?>? idOf = null)
    {
        _settingsPath = settingsPath;
        _idOf = idOf ?? WindowsId;
    }

    private Dictionary<string, string> Names => _names ??= AppSettings.Load(_settingsPath).DriveNames ?? new();

    /// <summary>The user's name for the drive, or null.</summary>
    public string? NameOf(string letter) => Names.TryGetValue(Key(letter), out var name) && name.Length > 0 ? name : null;

    /// <summary>
    /// The user's name, else the disk's label, else what kind of disc drive it is, with the
    /// letter after it; just the letter when none is known. A folder is returned as it is.
    /// </summary>
    public string Called(string letter, string? volumeLabel = null)
    {
        if (OutputLocation.IsFolder(letter))
            return letter;
        var name = NameOf(letter) ?? (string.IsNullOrWhiteSpace(volumeLabel) ? KindOf(_idOf(letter)) : volumeLabel.Trim());
        return name == null ? letter : $"{name} ({letter})";
    }

    /// <summary>False when it could not be saved: the name then lasts until the app is closed.</summary>
    public bool Rename(string letter, string? name)
    {
        var key = Key(letter);
        name = Regex.Replace(name ?? "", @"\s+", " ").Trim();
        void Change(Dictionary<string, string> names)
        {
            if (name.Length > 0)
                names[key] = name;
            else
                names.Remove(key);
        }
        Change(Names);
        var saved = AppSettings.Update(_settingsPath, s => Change(s.DriveNames ??= new()));
        Changed?.Invoke(this, EventArgs.Empty);
        return saved;
    }

    // Without an ID (a network drive) the name goes with the letter
    private string Key(string letter) => _idOf(letter) ?? letter.ToUpperInvariant();

    /// <summary>
    /// Windows' own record of which drive has the letter. It is read from the registry, so a
    /// drive that is ripping, asleep or stuck is never touched.
    /// </summary>
    private static string? WindowsId(string letter)
    {
        try
        {
            using var key = Registry.LocalMachine.OpenSubKey(@"SYSTEM\MountedDevices");
            return ReadId(key?.GetValue($@"\DosDevices\{letter.TrimEnd('\\').ToUpperInvariant()}") as byte[]);
        }
        catch (Exception ex) when (ex is System.Security.SecurityException or UnauthorizedAccessException or IOException) { return null; }
    }

    /// <summary>Disc and USB drives are stored as a device path with the serial number, disks as a short binary ID.</summary>
    internal static string? ReadId(byte[]? value)
    {
        if (value is not { Length: > 0 })
            return null;
        var path = value.Length % 2 == 0 ? Encoding.Unicode.GetString(value) : "";
        if (!path.StartsWith(@"\??\", StringComparison.Ordinal))
            return Convert.ToHexString(value);
        var end = path.LastIndexOf("#{", StringComparison.Ordinal); // the rest is the same for every drive
        return end < 0 ? path : path[..end];
    }

    /// <summary>"Blu-ray drive" or "DVD drive" from the model in a disc drive's ID; null for a disk.</summary>
    internal static string? KindOf(string? id)
    {
        var parts = id?.Split('#');
        if (parts is not { Length: >= 2 } || !parts[1].StartsWith("CdRom", StringComparison.OrdinalIgnoreCase))
            return null;
        // The serial number, in the part after, could hold these letters by chance
        return Regex.IsMatch(parts[1], @"BD-?(R|ROM|RE|DVD|RW)|BDDVD|Blu-?ray|[_ ]BD[_ -]", RegexOptions.IgnoreCase) ? "Blu-ray drive"
            : parts[1].Contains("DVD", StringComparison.OrdinalIgnoreCase) ? "DVD drive" : "Disc drive";
    }
}
