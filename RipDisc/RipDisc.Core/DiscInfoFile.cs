using System.Text.Encodings.Web;
using System.Text.Json;

namespace RipDisc.Core;

/// <summary>
/// Tells rip-audio.ps1 which CD this is and the names already found for it, so its tracks get their
/// names when MusicBrainz is too busy to answer as the rip starts. The script checks the CD's ID.
/// </summary>
public static class DiscInfoFile
{
    public static string DefaultFolder => Path.Combine(Path.GetDirectoryName(PackedScripts.DefaultRoot)!, "disc-info");

    /// <param name="match">Null, or only alike in its track lengths: just the ID is passed on.</param>
    /// <returns>The file, one for each drive; null when it could not be written.</returns>
    public static string? Write(string folder, string drive, string discId, MusicMatch? match)
    {
        if (match is { Exact: false })
            match = null;
        try
        {
            Directory.CreateDirectory(folder);
            var path = Path.Combine(folder, $"{char.ToUpperInvariant(drive[0])}.json");
            File.WriteAllText(path, JsonSerializer.Serialize(new
            {
                discId, releaseId = match?.ReleaseId ?? "", artist = match?.Artist ?? "", album = match?.Title ?? "", tracks = match?.TrackNames ?? Array.Empty<string>()
            }, new JsonSerializerOptions { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
            return path;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return null; }
    }
}
