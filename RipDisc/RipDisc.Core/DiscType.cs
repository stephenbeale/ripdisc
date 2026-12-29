namespace RipDisc.Core;

/// <summary>What kind of disc is in a drive, as far as its file system shows.</summary>
public enum DiscKind
{
    /// <summary>No disc, or it could not be read.</summary>
    Unknown,
    /// <summary>A music CD: MakeMKV cannot rip it; ripaudio can.</summary>
    AudioCd,
    Dvd,
    Bluray,
    /// <summary>Readable, but neither a video disc nor an audio CD.</summary>
    Data
}

/// <summary>
/// C# counterpart of Get-DiscTypeLabel in rip-disc.ps1, without the drive access: the
/// caller passes what it already read (the volume label and the drive's root folder).
/// </summary>
public static class DiscType
{
    /// <summary>
    /// Windows names an audio CD's volume "Audio CD" and shows each track as a .cda file;
    /// a video disc has BDMV (Blu-ray) or VIDEO_TS (DVD) at its root.
    /// </summary>
    public static DiscKind Detect(string? root, string? volumeLabel)
    {
        if (string.Equals(volumeLabel?.Trim(), "Audio CD", StringComparison.OrdinalIgnoreCase))
            return DiscKind.AudioCd;
        if (string.IsNullOrEmpty(root))
            return DiscKind.Unknown;
        try
        {
            if (!Directory.Exists(root))
                return DiscKind.Unknown;
            if (Directory.Exists(Path.Combine(root, "BDMV")))
                return DiscKind.Bluray;
            if (Directory.Exists(Path.Combine(root, "VIDEO_TS")))
                return DiscKind.Dvd;
            if (Directory.EnumerateFiles(root, "*.cda").Any())
                return DiscKind.AudioCd;
            return DiscKind.Data;
        }
        catch (IOException) { return DiscKind.Unknown; }
        catch (UnauthorizedAccessException) { return DiscKind.Unknown; }
    }
}

/// <summary>Finds ripaudio's rip-audio.ps1 and builds the command that rips an audio CD with it.</summary>
public static class RipAudioLauncher
{
    public const string ScriptName = "rip-audio.ps1";

    /// <summary>
    /// The ripaudio checkout beside the ripdisc one (repos side by side), found by walking up
    /// from <paramref name="startDir"/>: at each level, a "ripaudio" folder holding rip-audio.ps1.
    /// Null when there is none.
    /// </summary>
    public static string? FindScript(string startDir)
    {
        for (var dir = new DirectoryInfo(startDir); dir != null; dir = dir.Parent)
        {
            var candidate = Path.Combine(dir.FullName, "ripaudio", ScriptName);
            if (File.Exists(candidate))
                return candidate;
        }
        return null;
    }

    /// <summary>
    /// Arguments for powershell.exe: a window that stays open, the script and the drive.
    /// -OutputDrive only when one is given (the user changed it from the config default).
    /// </summary>
    public static string BuildArguments(string scriptPath, string drive, string? outputDrive)
    {
        var args = $"-NoProfile -NoExit -ExecutionPolicy Bypass -File \"{scriptPath}\" -Drive {LetterOnly(drive)}";
        if (!string.IsNullOrWhiteSpace(outputDrive))
            args += $" -OutputDrive {LetterOnly(outputDrive)}";
        return args;
    }

    /// <summary>The same command, for a person to paste into PowerShell.</summary>
    public static string BuildCommand(string? scriptPath, string drive, string? outputDrive)
    {
        var tail = $" -Drive {LetterOnly(drive)}" + (string.IsNullOrWhiteSpace(outputDrive) ? "" : $" -OutputDrive {LetterOnly(outputDrive)}");
        return scriptPath == null
            ? $".\\{ScriptName}{tail}"
            : $"cd \"{Path.GetDirectoryName(scriptPath)}\"; .\\{ScriptName}{tail}";
    }

    /// <summary>
    /// rip-audio.ps1: the configured path if it exists, else a "ripaudio" folder found walking
    /// up from the app's folder or from the config file's folder.
    /// </summary>
    public static string? FindScript(string? configuredPath, string appDir, string? configPath)
    {
        if (!string.IsNullOrWhiteSpace(configuredPath))
        {
            var p = configuredPath.Trim().Trim('"');
            if (Directory.Exists(p))
                p = Path.Combine(p, ScriptName);
            if (File.Exists(p))
                return p;
        }
        return FindScript(appDir) ?? (configPath != null && Path.GetDirectoryName(configPath) is { } dir ? FindScript(dir) : null);
    }

    /// <summary>
    /// The script the Music tab runs: the user's own ripaudio when it is there and new enough,
    /// else the copy carried in the app. Null when that could not be written.
    /// </summary>
    public static string? ScriptToRun(string? configuredPath, string appDir, string? configPath, string? packedRoot = null)
    {
        if (FindScript(configuredPath, appDir, configPath) is { } own && SupportsMusicTab(own))
            return own;
        try
        {
            var folder = Path.Combine(packedRoot ?? PackedScripts.DefaultRoot, "ripaudio");
            PackedScripts.Write("ripaudio/", folder);
            return Path.Combine(folder, ScriptName);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return null; }
    }

    /// <summary>Whether this rip-audio.ps1 has all the Music tab needs: no questions, audiobooks, your own folder, a folder per disc.</summary>
    public static bool SupportsMusicTab(string scriptPath)
    {
        try
        {
            var script = File.ReadAllText(scriptPath);
            return new[] { "[switch]$Unattended", "[switch]$Audiobook", "[string]$OutputFolder", "$script:SetDisc", "[string]$DiscInfo" }.All(p => script.Contains(p, StringComparison.OrdinalIgnoreCase));
        }
        catch (IOException) { return false; }
        catch (UnauthorizedAccessException) { return false; }
    }

    /// <summary>
    /// Arguments for a Music tab's rip: no window of its own, no questions (-Unattended), and
    /// every option the tab shows. Options left at their default are not passed.
    /// </summary>
    public static string BuildUnattendedArguments(string scriptPath, RipAudioOptions o)
    {
        var args = new List<string> { "-NoProfile", "-NonInteractive", "-ExecutionPolicy Bypass", $"-File \"{scriptPath}\"" };
        if (!o.Queue)
            args.Add($"-Drive {LetterOnly(o.Drive)}");
        if (!string.IsNullOrWhiteSpace(o.OutputFolder))
            args.Add($"-OutputFolder \"{o.OutputFolder.TrimEnd('\\')}\"");
        else if (!string.IsNullOrWhiteSpace(o.OutputDrive))
            args.Add($"-OutputDrive {LetterOnly(o.OutputDrive)}");
        if (o.Audiobook)
            args.Add("-Audiobook");
        if (o.Audiobook && o.TotalDiscs > 0)
            args.Add($"-TotalDiscs {o.TotalDiscs}");
        if (!string.IsNullOrWhiteSpace(o.Album))
            args.Add($"-album \"{Quote(o.Album)}\"");
        if (!string.IsNullOrWhiteSpace(o.Artist))
            args.Add($"-artist \"{Quote(o.Artist)}\"");
        if (!string.IsNullOrWhiteSpace(o.Format) && o.Format != "flac")
            args.Add($"-format \"{o.Format}\"");
        if (o.Quality > 0)
            args.Add($"-Quality {o.Quality}");
        if (o.DiscNum > 0)
            args.Add($"-Disc {o.DiscNum}");
        if (o.ParanoiaLevel >= 0)
            args.Add($"-ParanoiaLevel {o.ParanoiaLevel}");
        if (o.Retries > 0)
            args.Add($"-Retries {o.Retries}");
        if (o.RequireMusicBrainz)
            args.Add("-RequireMusicBrainz");
        if (o.CheckEbayPrice)
            args.Add("-CheckEbayPrice");
        if (!o.CoverArt)
            args.Add("-NoCoverArt");
        if (o.Queue)
            args.Add("-Queue");
        else if (!string.IsNullOrWhiteSpace(o.DiscInfo))
            args.Add($"-DiscInfo \"{o.DiscInfo}\"");
        args.Add("-Unattended");
        return string.Join(" ", args);
    }

    // A double quote cannot appear inside a quoted argument here; album names rarely have one
    private static string Quote(string s) => s.Trim().Replace("\"", "'");

    private static string LetterOnly(string drive) => drive.Trim().TrimEnd('\\', ':').ToUpperInvariant();
}
