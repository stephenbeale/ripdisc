namespace RipDisc.Core;

/// <summary>
/// What each running job in one RipDisc window is using, so two jobs never share a disc
/// drive, a title or the encode queue. Two rips of one title would share the temp folder
/// (C:\Video\Title) and the output folder; two queue runs would encode the same jobs.
/// Thread-safe; an owner holds at most one claim at a time.
/// </summary>
public class RunClaims
{
    private readonly object _lock = new();
    private readonly Dictionary<object, Claim> _claims = new();

    private sealed record Claim(string? Drive, string? Title, bool Queue, string Name);

    /// <summary>
    /// Claims a drive and title for a rip. Returns null when claimed, or why not.
    /// <paramref name="name"/> is how the other job is named in messages ("tab 2").
    /// </summary>
    public string? TryClaimRip(object owner, string drive, string title, string name)
    {
        var d = Norm(drive);
        var t = Norm(title);
        lock (_lock)
        {
            foreach (var (other, c) in _claims)
            {
                if (ReferenceEquals(other, owner))
                    continue;
                if (d != null && string.Equals(c.Drive, d, StringComparison.OrdinalIgnoreCase))
                    return $"{drive.Trim()} is already being ripped in {c.Name}. Pick another drive, or wait until that rip finishes.";
                if (t != null && string.Equals(c.Title, t, StringComparison.OrdinalIgnoreCase))
                    return $"\"{title.Trim()}\" is already being ripped in {c.Name}. Two rips of one title would share its folders: wait until that rip finishes.";
            }
            _claims[owner] = new Claim(d, t, false, name);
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
    /// title stays claimed: its folders are still in use.
    /// </summary>
    public void ReleaseDrive(object owner)
    {
        lock (_lock)
        {
            if (_claims.TryGetValue(owner, out var claim))
                _claims[owner] = claim with { Drive = null };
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
