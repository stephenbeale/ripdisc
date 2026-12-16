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

    private static string LetterOnly(string drive) => drive.Trim().TrimEnd('\\', ':').ToUpperInvariant();
}
