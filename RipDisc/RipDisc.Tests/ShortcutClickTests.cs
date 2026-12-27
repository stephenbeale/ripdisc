using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class ShortcutClickTests
{
    [Theory]
    [InlineData(5_000, 0, false)]       // the window is not there yet
    [InlineData(5_000, 9_000, false)]   // clicked again while it was opening
    [InlineData(9_500, 9_000, false)]   // just as it appeared
    [InlineData(20_000, 9_000, true)]   // later: a new tab is wanted
    [InlineData(0, 9_000, true)]        // an older copy, which does not say when
    public void WantsNewTab_OnlyOnceTheWindowWasThere(long clicked, long shown, bool expected) =>
        Assert.Equal(expected, ShortcutClick.WantsNewTab(clicked, shown));
}
