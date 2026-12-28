namespace RipDisc.Core;

/// <summary>
/// What each running job in one RipDisc window is using, so two jobs never share a disc
/// drive, a temp folder or the encode queue. Discs and seasons of one title have their own temp
/// folders and can run together; two queue runs would encode the same jobs.
/// Thread-safe; an owner holds at most one claim at a time.
/// </summary>
public class RunClaims
{
    private readonly object _lock = new();
    private readonly Dictionary<object, Claim> _claims = new();

    private sealed record Claim(string? Drive, string? Folder, bool Queue, string Name, string? FinalFolder = null);

    /// <summary>
    /// Claims a drive and temp folder for a rip. Returns null when claimed, or why not.
    /// <paramref name="what"/> names the rip in the message; <paramref name="workFolder"/> is its
    /// temp folder (the name itself when there is none, as for a music CD).
    /// <paramref name="name"/> is how the other job is named in messages ("tab 2").
    /// </summary>
    public string? TryClaimRip(object owner, string drive, string what, string name, string? workFolder = null, string? finalFolder = null)
    {
        var d = Norm(drive);
        var t = Norm(workFolder ?? what);
        lock (_lock)
        {
            foreach (var (other, c) in _claims)
            {
                if (ReferenceEquals(other, owner))
                    continue;
                if (d != null && string.Equals(c.Drive, d, StringComparison.OrdinalIgnoreCase))
                    return $"{drive.Trim()} is already being ripped in {c.Name}. Pick another drive, or wait until that rip finishes.";
                if (t != null && string.Equals(c.Folder, t, StringComparison.OrdinalIgnoreCase))
                    return $"{what.Trim()} is already being ripped in {c.Name}. If this is another disc, change the disc number (or the season). Otherwise wait until that rip finishes.";
            }
            _claims[owner] = new Claim(d, t, false, name, Norm(finalFolder));
            return null;
        }
    }

    /// <summary>Claims the encode queue. Returns null when claimed, or why not.</summary>
    public string? TryClaimQueue(object owner, string name)
    {
        lock (_lock)
        {
            foreach (var (other, c) in _claims)
            {
                if (!ReferenceEquals(other, owner) && c.Queue)
                    return $"The encode queue is already being processed in {c.Name}.";
            }
            _claims[owner] = new Claim(null, null, true, name);
            return null;
        }
    }

    public void Release(object owner)
    {
        lock (_lock)
            _claims.Remove(owner);
    }

    /// <summary>
    /// Frees the drive once the disc is ripped and ejected, while the encode carries on. The
    /// temp folder stays claimed: it is still in use.
    /// </summary>
    public void ReleaseDrive(object owner)
    {
        lock (_lock)
        {
            if (_claims.TryGetValue(owner, out var claim))
                _claims[owner] = claim with { Drive = null };
        }
    }

    /// <summary>Whether another job will save its finished files in this folder, which may not exist yet.</summary>
    public bool IsFinalFolderInUse(object owner, string folder)
    {
        lock (_lock)
            return _claims.Any(kv => !ReferenceEquals(kv.Key, owner) && string.Equals(kv.Value.FinalFolder, folder, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Whether any job will save its finished files in this folder or below it.</summary>
    public bool IsSavingInto(string folder) => SavingInto(folder).Count > 0;

    /// <summary>The folders jobs will save their finished files in: this one or any below it.</summary>
    public IReadOnlyList<string> SavingInto(string folder)
    {
        var below = folder.TrimEnd('\\') + "\\";
        lock (_lock)
            return _claims.Values.Where(c => c.FinalFolder != null && (c.FinalFolder.TrimEnd('\\') + "\\").StartsWith(below, StringComparison.OrdinalIgnoreCase))
                .Select(c => c.FinalFolder!.TrimEnd('\\')).Distinct(StringComparer.OrdinalIgnoreCase).Order(StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>The user chose another folder for the finished files.</summary>
    public void ChangeFinalFolder(object owner, string folder)
    {
        lock (_lock)
        {
            if (_claims.TryGetValue(owner, out var claim))
                _claims[owner] = claim with { FinalFolder = folder };
        }
    }

    /// <summary>Drives claimed by jobs other than <paramref name="except"/>.</summary>
    public IReadOnlyList<string> DrivesInUse(object? except = null)
    {
        lock (_lock)
            return _claims.Where(kv => !ReferenceEquals(kv.Key, except) && kv.Value.Drive != null)
                .Select(kv => kv.Value.Drive!).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }

    private static string? Norm(string? s)
    {
        var v = s?.Trim();
        return string.IsNullOrEmpty(v) ? null : v;
    }
}
