using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>How wide the tabs of the Windows app are.</summary>
public static class TabWidths
{
    /// <summary>
    /// The text to measure for a tab's name: the progress or mark in front ("7% ", a tick) counts
    /// as "100% ", so the tab stays the same width from start to finish.
    /// </summary>
    public static string Room(string caption) => Regex.Replace(caption, @"^(?:STALLED|\d+%|[\u25B6\u2713\u2717\u25A0]) ", "100% ");

    /// <summary>The widths wanted, or when they do not fit, the widest ones cut to the same width.</summary>
    /// <param name="least">Never narrower than this, even when that does not fit.</param>
    public static int[] Fit(IReadOnlyList<int> wanted, int available, int least)
    {
        var room = available;
        var left = wanted.Count;
        foreach (var width in wanted.OrderBy(w => w))
        {
            if (width > room / left)
            {
                var most = Math.Max(least, room / left);
                return wanted.Select(w => Math.Min(w, most)).ToArray();
            }
            room -= width;
            left--;
        }
        return wanted.ToArray();
    }
}
