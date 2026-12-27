namespace RipDisc.Core;

/// <summary>What a click on the app's shortcut means while the app is already running.</summary>
public static class ShortcutClick
{
    /// <summary>
    /// A new tab, unless the click was made while the first window was still appearing: that one
    /// was only impatience. Times are in Windows' milliseconds since it started.
    /// </summary>
    /// <param name="clicked">When the second copy started; 0 when it did not say.</param>
    /// <param name="shown">When the window appeared; 0 when it has not yet.</param>
    public static bool WantsNewTab(long clicked, long shown) => shown > 0 && (clicked <= 0 || clicked > shown + 1500);
}
