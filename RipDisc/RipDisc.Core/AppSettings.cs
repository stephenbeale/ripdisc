using System.Text.Json;

namespace RipDisc.Core;

/// <summary>
/// Choices the Windows app remembers between runs. Kept per user, apart from
/// ripdisc-config.json, so the app never rewrites the config the scripts share.
/// </summary>
public class AppSettings
{
    public static string DefaultPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "RipTools", "ripdiscgui-settings.json");

    public bool OpenFolderWhenDone { get; set; } = true;

    /// <summary>A missing or unreadable file means the defaults.</summary>
    public static AppSettings Load(string path)
    {
        try
        {
            return JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(path)) ?? new AppSettings();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return new AppSettings();
        }
    }

    /// <summary>Returns false when the file could not be written; the choice then lasts for this run only.</summary>
    public bool Save(string path)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, JsonSerializer.Serialize(this));
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }
}
