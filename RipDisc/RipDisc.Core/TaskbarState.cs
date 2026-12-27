namespace RipDisc.Core;

/// <summary>What the taskbar button shows for all tabs together. Percent is null while a rip has no figure yet.</summary>
public readonly record struct TaskbarState(bool Running, int? Percent, bool Failed)
{
    /// <param name="running">Each running rip's progress, 0-100, or null when it is not known.</param>
    /// <param name="failed">A rip failed and the window has not been looked at since.</param>
    public static TaskbarState Of(IReadOnlyCollection<double?> running, bool failed)
    {
        // The average of the rips that have a figure, so one that is only starting does not hide the others
        var known = running.OfType<double>().ToList();
        return new TaskbarState(running.Count > 0, known.Count > 0 ? (int)Math.Clamp(known.Average(), 0, 100) : null, failed);
    }
}
