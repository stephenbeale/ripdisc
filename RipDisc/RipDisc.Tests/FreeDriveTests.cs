using RipDisc.Core;
using static RipDisc.Core.DriveUse;

namespace RipDisc.Tests;

public class FreeDriveTests
{
    [Theory]
    [InlineData(1, 0, Busy, VideoDisc)]              // the default is busy: the next one
    [InlineData(2, 0, Busy, NoDisc, VideoDisc)]      // a drive with a film beats an empty one
    [InlineData(2, 1, VideoDisc, Busy, VideoDisc)]   // equal: the next down the list
    [InlineData(0, 2, VideoDisc, Busy, Busy)]        // wraps round
    [InlineData(0, 0, NoDisc, VideoDisc)]            // not busy: left alone
    [InlineData(0, 0, Busy, Busy)]                   // nothing free: left alone
    [InlineData(1, 0, Missing, VideoDisc)]           // the default is unplugged: a connected one
    [InlineData(0, 0, Missing, Busy)]                // nothing free: left alone, so the list says why
    [InlineData(0, 0, Busy)]
    [InlineData(-1, -1)]
    public void Pick(int expected, int selected, params DriveUse[] drives) =>
        Assert.Equal(expected, FreeDrive.Pick(drives, selected));
}
