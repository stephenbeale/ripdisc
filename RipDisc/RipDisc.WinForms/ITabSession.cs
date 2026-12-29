namespace RipDisc.WinForms;

/// <summary>What the window needs from a tab: a DVD/Blu-ray tab or a Music tab.</summary>
internal interface ITabSession
{
    string TabName { get; set; }
    bool IsRunning { get; }
    Button StartButton { get; }
    string Caption { get; }
    /// <summary>The end of the caption that is never cut off in a narrow tab ("S2 D1"); may be empty.</summary>
    string CaptionDetail { get; }
    string Status { get; }
    /// <summary>0-100 of the running rip, or null when it is not known.</summary>
    double? Progress { get; }
    /// <summary>The last run failed.</summary>
    bool Failed { get; }
    /// <summary>The last run's log file, or the folder of logs after a queue run. Null before any run.</summary>
    string? LogLocation { get; }
    void StopRun();
    Task RefreshOpticalDrivesAsync();
    /// <summary>A disc went into one of these drives; called before the drives are read again.</summary>
    void DiscInserted(IReadOnlyCollection<string> drives, bool inFront);
    /// <summary>The settings were changed; a running rip keeps the ones it started with.</summary>
    void ReloadConfig();
    /// <summary>The switch at the top: the user wants this tab to rip the other kind of disc.</summary>
    event EventHandler? OtherKindWanted;
    event EventHandler? CaptionChanged;
    event EventHandler? RunningChanged;
    /// <summary>The user wants to read this log file.</summary>
    event EventHandler<string>? LogRequested;
    event EventHandler? AttentionNeeded;
    /// <summary>The disc is done with, though the tab still works on its files.</summary>
    event EventHandler? DriveFreed;
}

/// <summary>A DVD tab found a music CD and the user chose a Music tab for it.</summary>
internal sealed record MusicTabRequest(string Drive, IReadOnlyList<string> MusicDrives, string? OutputDrive, bool CloseRequestingTab);
