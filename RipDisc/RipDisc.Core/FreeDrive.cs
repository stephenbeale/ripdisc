namespace RipDisc.Core;

/// <summary>How useful a drive in the list is for a new rip, best first.</summary>
public enum DriveUse { VideoDisc, UnknownDisc, NoDisc, MusicCd, NotRead, Busy, Missing }

/// <summary>Moves the selection off a drive that is in use or not connected.</summary>
public static class FreeDrive
{
    /// <summary>
    /// The drive to select: the current one unless it is busy or missing, else the most useful free
    /// drive, the next one down the list (wrapping round) when several are equal. Stays put
    /// when no drive is free.
    /// </summary>
    public static int Pick(IReadOnlyList<DriveUse> drives, int selected)
    {
        if (selected < 0 || selected >= drives.Count || drives[selected] < DriveUse.Busy)
            return selected;
        return Enumerable.Range(1, drives.Count - 1)
            .Select(step => (selected + step) % drives.Count)
            .Where(i => drives[i] < DriveUse.Busy)
            .OrderBy(i => drives[i])
            .DefaultIfEmpty(selected)
            .First();
    }
}
