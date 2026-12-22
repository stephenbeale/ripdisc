using System.Text.Json;

namespace RipDisc.Core;

/// <summary>A subtitle stream in a video file, as ffprobe reports it.</summary>
public sealed record SubtitleStream(int Index, string Codec, string Language, bool Forced);

/// <summary>A subtitle stream to copy out, and the file name it gets beside the video.</summary>
public sealed record SubtitleSidecar(int Index, string FileName);

/// <summary>
/// Keeping a Blu-ray film's subtitles. MP4 cannot hold Blu-ray picture subtitles (PGS), so
/// HandBrake keeps only the forced ones (burned in) and the rest are lost with the MKV.
/// These helpers pick the tracks worth keeping and name them so Jellyfin offers them; the
/// pipeline copies them out with ffmpeg. Same rules as Load-Config.ps1 (Save-BluraySubtitles).
/// </summary>
public static class BluraySubtitles
{
    public const string PgsCodec = "hdmv_pgs_subtitle";

    public static string FfprobeArguments(string videoPath) =>
        $"-v error -select_streams s -show_entries stream=index,codec_name:stream_tags=language:stream_disposition=forced -of json \"{videoPath}\"";

    /// <summary>One ffmpeg pass: copy only, never overwrite (-n).</summary>
    public static string FfmpegArguments(string mkvPath, string outputDir, IEnumerable<SubtitleSidecar> sidecars) =>
        $"-v error -n -i \"{mkvPath}\" " +
        string.Join(" ", sidecars.Select(s => $"-map 0:{s.Index} -c copy \"{Path.Combine(outputDir, s.FileName)}\""));

    /// <summary>Reads ffprobe's JSON. Unreadable output gives no streams.</summary>
    public static IReadOnlyList<SubtitleStream> ParseFfprobeJson(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
            return Array.Empty<SubtitleStream>();
        var start = json.IndexOf('{');
        if (start < 0)
            return Array.Empty<SubtitleStream>();
        try
        {
            using var doc = JsonDocument.Parse(json[start..]);
            if (!doc.RootElement.TryGetProperty("streams", out var streams) || streams.ValueKind != JsonValueKind.Array)
                return Array.Empty<SubtitleStream>();
            var result = new List<SubtitleStream>();
            foreach (var s in streams.EnumerateArray())
            {
                var index = s.TryGetProperty("index", out var i) && i.TryGetInt32(out var n) ? n : -1;
                if (index < 0)
                    continue;
                var codec = s.TryGetProperty("codec_name", out var c) ? c.GetString() ?? "" : "";
                var language = s.TryGetProperty("tags", out var t) && t.TryGetProperty("language", out var l) ? l.GetString() ?? "" : "";
                var forced = s.TryGetProperty("disposition", out var d) && d.TryGetProperty("forced", out var f) && f.TryGetInt32(out var fv) && fv == 1;
                result.Add(new SubtitleStream(index, codec, language, forced));
            }
            return result;
        }
        catch (JsonException)
        {
            return Array.Empty<SubtitleStream>();
        }
    }

    /// <summary>
    /// Blu-ray picture subtitles worth keeping: English and untagged tracks, plus every forced
    /// track; with no English track at all, every track.
    /// </summary>
    public static IReadOnlyList<SubtitleStream> SelectToKeep(IEnumerable<SubtitleStream> streams)
    {
        var pgs = streams.Where(s => s.Codec == PgsCodec).ToList();
        if (!pgs.Any(s => IsEnglish(s.Language)))
            return pgs;
        return pgs.Where(s => s.Forced || string.IsNullOrEmpty(s.Language) || IsEnglish(s.Language) || s.Language == "und").ToList();
    }

    /// <summary>
    /// "&lt;video base&gt;.eng.sup", "&lt;video base&gt;.eng.forced.sup"; a second track with the same
    /// language and flag gets ".2", ".3"... Names in <paramref name="taken"/> are avoided.
    /// </summary>
    public static IReadOnlyList<SubtitleSidecar> SidecarNames(string videoBaseName, IEnumerable<SubtitleStream> streams, IEnumerable<string> taken)
    {
        var used = new HashSet<string>(taken, StringComparer.OrdinalIgnoreCase);
        var result = new List<SubtitleSidecar>();
        foreach (var s in streams)
        {
            var lang = string.IsNullOrEmpty(s.Language) ? "und" : s.Language.ToLowerInvariant();
            var stem = $"{videoBaseName}.{lang}{(s.Forced ? ".forced" : "")}";
            var name = $"{stem}.sup";
            for (var k = 2; used.Contains(name); k++)
                name = $"{stem}.{k}.sup";
            used.Add(name);
            result.Add(new SubtitleSidecar(s.Index, name));
        }
        return result;
    }

    /// <summary>End-of-rip help: what was saved, then other places to get subtitles.</summary>
    public static IReadOnlyList<string> HelpLines(string title, string? imdbId, IReadOnlyCollection<string> saved)
    {
        var lines = new List<string>();
        if (saved.Count > 0)
        {
            lines.Add("Saved from the disc (Jellyfin shows them as subtitle choices):");
            lines.AddRange(saved.Select(s => "  " + s));
        }
        else
        {
            lines.Add("No subtitle tracks were saved from the disc (MP4 cannot hold Blu-ray subtitles).");
        }
        lines.Add("Other ways to get subtitles:");
        lines.Add("  1. Jellyfin: open the film > ... > Edit subtitles > Search (needs the free Open Subtitles plugin)");
        var digits = imdbId != null && imdbId.StartsWith("tt") && imdbId.Length > 2 && imdbId[2..].All(char.IsDigit) ? imdbId[2..] : null;
        var url = digits != null
            ? $"https://www.opensubtitles.org/en/search/sublanguageid-eng/imdbid-{digits}"
            : $"https://www.opensubtitles.org/en/search2/sublanguageid-eng/moviename-{Uri.EscapeDataString(title)}";
        lines.Add($"  2. OpenSubtitles: {url}");
        lines.Add("  3. Subtitle Edit (free) turns a .sup into a text .srt, for players that cannot show picture subtitles");
        return lines;
    }

    private static bool IsEnglish(string language) =>
        language.Equals("eng", StringComparison.OrdinalIgnoreCase) || language.Equals("en", StringComparison.OrdinalIgnoreCase);
}
